"""Tests des outils fichiers Intrabot, exécutés au build de l'image (stdlib + httpx).

Graph est simulé par un httpx.MockTransport : aucun appel réseau.
    python -m unittest discover -s /tmp/tests -v
"""

from __future__ import annotations

import asyncio
import base64
import io
import json
import unittest
import urllib.parse
import zipfile
from typing import get_type_hints

import httpx

import ms_graph_mcp  # noqa: F401  (enregistre les outils)
from ms_graph_mcp import intrabot_files as f
from ms_graph_mcp.allowlists import READ_TOOL_NAME_SET, resolve_read_tools
from ms_graph_mcp.tooling import get_registry

HOST = "intrapolefr.sharepoint.com"
DRIVE = "b!PCJbxIgEV020TmDnwuVb0_spky8NF75Mp0HUvzdb_4tdIgTSthMCSL6wa6m5T8S3"
FOLDER_URL = (
    f"https://{HOST}/sites/intrapole.fr-Marketing/Shared%20Documents/Forms/AllItems.aspx"
    "?e=5%3A138eef&sharingv2=true&fromShare=true&at=9"
    "&FolderCTID=0x0120006E4666EE421739429C90B8778A5E460C"
    "&id=%2Fsites%2Fintrapole%2Efr%2DMarketing%2FShared%20Documents%2FGrowth%20Engine"
)
LIB = f"https://{HOST}/sites/intrapole.fr-Marketing/Shared%20Documents"


def decode_share(share: str) -> str:
    raw = share[2:]
    return base64.urlsafe_b64decode(raw + "=" * (-len(raw) % 4)).decode()


def item(id_: str, name: str, *, folder: bool = False, size: int = 10) -> dict:
    out = {
        "id": id_,
        "name": name,
        "webUrl": f"{LIB}/{name}",
        "size": size,
        "parentReference": {"driveId": DRIVE, "path": f"/drives/{DRIVE}/root:/Growth Engine"},
        "lastModifiedDateTime": "2026-10-15T09:11:34Z",
    }
    out["folder" if folder else "file"] = (
        {"childCount": 2} if folder else {"mimeType": "text/plain"}
    )
    return out


class FakeGraph:
    def __init__(self) -> None:
        self.routes: dict[tuple[str, str], object] = {}
        self.calls: list[httpx.Request] = []

    def on(self, method: str, path: str, response: object) -> None:
        self.routes[(method, path)] = response

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.calls.append(request)
        path = urllib.parse.unquote(request.url.path)
        if request.url.host == "download.example":
            self.download_auth = request.headers.get("authorization")
            return httpx.Response(200, content=self.routes[("DL", path)])
        path = path.removeprefix("/v1.0")
        resp = self.routes.get((request.method, path))
        if resp is None and path.startswith("/shares/"):
            resp = self.routes.get((request.method, "/shares/*"))
        if resp is None:
            return httpx.Response(404, json={"error": {"code": "itemNotFound", "message": "nope"}})
        if callable(resp):
            resp = resp(request)
        if isinstance(resp, httpx.Response):
            return resp
        return httpx.Response(200, json=resp)

    def install(self) -> None:
        transport = httpx.MockTransport(self.handler)
        f._client = lambda **kw: httpx.AsyncClient(transport=transport, **kw)


def call(tool, **args):
    model = get_type_hints(tool)["params"]
    return asyncio.run(tool(model(**args), {"access_token": "tok"}))


def make_zip(files: dict[str, str]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for name, content in files.items():
            zf.writestr(name, content)
    return buf.getvalue()


class ResolveUrlTests(unittest.TestCase):
    def setUp(self) -> None:
        self.g = FakeGraph()
        self.g.install()

    def test_vue_dossier_resolue_par_shares_avec_enfants(self) -> None:
        seen = []

        def shares(request):
            seen.append(decode_share(request.url.path.split("/")[3]))
            return item("FOLDER", "Growth Engine", folder=True)

        self.g.on("GET", "/shares/*", shares)
        self.g.on(
            "GET",
            f"/drives/{DRIVE}/items/FOLDER/children",
            {
                "value": [
                    item("F2", "b.txt"),
                    item("D1", "03_EVENTSOFT", folder=True),
                    item("F1", "A.txt"),
                ]
            },
        )
        out = call(f.files_resolve_url, url=FOLDER_URL)
        self.assertEqual(seen[0], f"{LIB}/Growth%20Engine")
        self.assertTrue(out["resolved"])
        self.assertEqual(out["item"]["type"], "folder")
        self.assertEqual([c["name"] for c in out["children"]], ["03_EVENTSOFT", "A.txt", "b.txt"])
        self.assertEqual(out["children"][1]["drive_id"], DRIVE)
        self.assertFalse(out["children_truncated"])

    def test_repli_par_chemin_quand_shares_echoue(self) -> None:
        url = FOLDER_URL.replace(
            "Growth%20Engine",
            "Growth%20Engine%2F03%5FEVENTSOFT%2F01%5FPositionnement%2FPositionnement%5FEventSoft%2Etxt",
        )
        self.g.on("GET", f"/sites/{HOST}:/sites/intrapole.fr-Marketing", {"id": "SITE"})
        self.g.on(
            "GET",
            "/sites/SITE/drives",
            {
                "value": [
                    {
                        "id": "OTHER",
                        "webUrl": f"https://{HOST}/sites/intrapole.fr-Marketing/Shared%20Doc",
                    },
                    {"id": DRIVE, "webUrl": LIB},
                ]
            },
        )
        self.g.on(
            "GET",
            f"/drives/{DRIVE}/root:/Growth Engine/03_EVENTSOFT/01_Positionnement/Positionnement_EventSoft.txt",
            item("FILE", "Positionnement_EventSoft.txt"),
        )
        out = call(f.files_resolve_url, url=url)
        self.assertEqual(out["method"], "path")
        self.assertEqual(out["item"]["id"], "FILE")
        self.assertNotIn("children", out)

    def test_lien_loop(self) -> None:
        nav = base64.urlsafe_b64encode(
            b"s=%2Fcontentstorage%2FCSP&d=b%21LOOPDRIVE&f=01LOOPITEM"
        ).decode()
        inner = json.dumps({"u": f"https://{HOST}/contentstorage/CSP_x?nav={nav}"})
        url = "https://loop.cloud.microsoft/p/" + base64.urlsafe_b64encode(
            inner.encode()
        ).decode().rstrip("=")
        self.g.on("GET", "/drives/b!LOOPDRIVE/items/01LOOPITEM", item("01LOOPITEM", "Page.loop"))
        out = call(f.files_resolve_url, url=url)
        self.assertEqual(out["method"], "loop")
        self.assertEqual(out["item"]["name"], "Page.loop")

    def test_hote_inconnu_refuse_sans_appel(self) -> None:
        out = call(f.files_resolve_url, url="https://evil.example/sites/x/Shared%20Documents/a.txt")
        self.assertEqual(out["error"], "INVALID_ARGUMENTS")
        self.assertEqual(self.g.calls, [])

    def test_acces_refuse(self) -> None:
        def forbidden(request):
            return httpx.Response(403, json={"error": {"message": "accessDenied"}})

        f._client = lambda **kw: httpx.AsyncClient(transport=httpx.MockTransport(forbidden), **kw)
        out = call(f.files_resolve_url, url=FOLDER_URL)
        self.assertEqual(out["error"], "ACCESS_DENIED")
        self.assertFalse(out["retryable"])

    def test_chemins_serveur(self) -> None:
        p = urllib.parse.urlparse
        self.assertEqual(
            f._server_relative_path(p(FOLDER_URL)),
            "/sites/intrapole.fr-Marketing/Shared Documents/Growth Engine",
        )
        self.assertEqual(
            f._server_relative_path(p(f"{LIB}/Forms/AllItems.aspx")),
            "/sites/intrapole.fr-Marketing/Shared Documents",
        )
        self.assertEqual(
            f._server_relative_path(p(f"https://{HOST}/:w:/r/sites/X/Docs/a.docx?d=1")),
            "/sites/X/Docs/a.docx",
        )
        self.assertIsNone(f._server_relative_path(p(f"https://{HOST}/:f:/s/X/EabcDEF")))
        self.assertIsNone(
            f._server_relative_path(
                p(f"https://{HOST}/sites/X/_layouts/15/Doc.aspx?sourcedoc=%7B1%7D")
            )
        )


class SearchTests(unittest.TestCase):
    def setUp(self) -> None:
        self.g = FakeGraph()
        self.g.install()
        self.queries: list[str] = []

    def _search(self, hits_for: dict[str, list]) -> None:
        def route(request):
            q = json.loads(request.content)["requests"][0]["query"]["queryString"]
            self.queries.append(q)
            hits = [
                {"resource": r, "summary": "<c0>Positionnement</c0> stratégique<ddd/>"}
                for r in hits_for.get(q, [])
            ]
            return {"value": [{"hitsContainers": [{"hits": hits, "total": len(hits)}]}]}

        self.g.on("POST", "/search/query", route)

    def test_nom_de_fichier_exact(self) -> None:
        self._search(
            {
                'filename:"Positionnement_EventSoft.txt"': [
                    item("FILE", "Positionnement_EventSoft.txt")
                ]
            }
        )
        out = call(f.files_search, query="Positionnement_EventSoft.txt")
        self.assertEqual(self.queries, ['filename:"Positionnement_EventSoft.txt"'])
        self.assertEqual(out["results"][0]["excerpt"], "Positionnement stratégique")

    def test_repli_sans_ponctuation_puis_indice(self) -> None:
        self._search({})
        out = call(f.files_search, query="Growth_Engine")
        self.assertEqual(self.queries, ["Growth_Engine", "Growth Engine"])
        self.assertEqual(out["returned"], 0)
        self.assertIn("files_resolve_url", out["hint"])


class ContentTests(unittest.TestCase):
    def setUp(self) -> None:
        self.g = FakeGraph()
        self.g.install()

    def _file(self, name: str, data: bytes, mime: str = "text/plain") -> None:
        meta = item("FILE", name, size=len(data))
        meta["file"] = {"mimeType": mime}
        self.g.on("GET", f"/drives/{DRIVE}/items/FILE", meta)
        self.g.on(
            "GET",
            f"/drives/{DRIVE}/items/FILE/content",
            httpx.Response(302, headers={"Location": "https://download.example/blob"}),
        )
        self.g.on("DL", "/blob", data)

    def test_pagination_texte(self) -> None:
        text = ("é" * 100 + "\n") * 240  # 24 240 caractères
        self._file("Positionnement_EventSoft.txt", text.encode("utf-8"))
        first = call(f.files_get_content, drive_id=DRIVE, item_id="FILE")
        self.assertEqual(first["total_chars"], len(text))
        self.assertTrue(first["truncated"])
        self.assertEqual(first["next_offset"], 12000)
        self.assertIsNone(
            self.g.download_auth, "le token ne doit pas partir vers l'hôte de téléchargement"
        )
        second = call(
            f.files_get_content, drive_id=DRIVE, item_id="FILE", offset=12000, max_chars=20000
        )
        self.assertFalse(second["truncated"])
        self.assertIsNone(second["next_offset"])
        self.assertEqual(first["content"] + second["content"], text)

    def test_cp1252(self) -> None:
        self._file("vieux.csv", "Société;Montant".encode("cp1252"))
        self.assertEqual(
            call(f.files_get_content, drive_id=DRIVE, item_id="FILE")["content"], "Société;Montant"
        )

    def test_docx(self) -> None:
        w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        doc = (
            f"<w:document {w}><w:body><w:p><w:r><w:t>Titre</w:t></w:r></w:p>"
            "<w:p><w:r><w:t>A</w:t><w:tab/><w:t>B</w:t></w:r></w:p></w:body></w:document>"
        )
        self._file(
            "cdc.docx",
            make_zip({"word/document.xml": doc}),
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        self.assertEqual(
            call(f.files_get_content, drive_id=DRIVE, item_id="FILE")["content"], "Titre\nA\tB"
        )

    def test_pptx_ordre_naturel(self) -> None:
        a = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'

        def slide(t: str) -> str:
            return f'<p:sld xmlns:p="x" {a}><a:p><a:r><a:t>{t}</a:t></a:r></a:p></p:sld>'

        self._file(
            "deck.pptx",
            make_zip(
                {"ppt/slides/slide10.xml": slide("dix"), "ppt/slides/slide2.xml": slide("deux")}
            ),
        )
        content = call(f.files_get_content, drive_id=DRIVE, item_id="FILE")["content"]
        self.assertLess(content.index("deux"), content.index("dix"))

    def test_xlsx(self) -> None:
        s = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        zipped = make_zip(
            {
                "xl/workbook.xml": f'<workbook {s}><sheets><sheet name="Budget"/></sheets></workbook>',
                "xl/sharedStrings.xml": f"<sst {s}><si><t>Poste</t></si><si><t>Montant</t></si></sst>",
                "xl/worksheets/sheet1.xml": f'<worksheet {s}><sheetData><row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row>'
                '<row><c t="inlineStr"><is><t>Salle</t></is></c><c><v>1200</v></c></row></sheetData></worksheet>',
            }
        )
        self._file("budget.xlsx", zipped)
        self.assertEqual(
            call(f.files_get_content, drive_id=DRIVE, item_id="FILE")["content"],
            "--- Feuille « Budget » ---\nPoste\tMontant\nSalle\t1200",
        )

    def test_pdf_non_pris_en_charge_sans_telechargement(self) -> None:
        self._file("brochure.pdf", b"%PDF", "application/pdf")
        out = call(f.files_get_content, drive_id=DRIVE, item_id="FILE")
        self.assertTrue(out["unsupported"])
        self.assertFalse(any(r.url.path.endswith("/content") for r in self.g.calls))

    def test_dossier(self) -> None:
        self.g.on("GET", f"/drives/{DRIVE}/items/FILE", item("FILE", "Growth Engine", folder=True))
        out = call(f.files_get_content, drive_id=DRIVE, item_id="FILE")
        self.assertEqual(out["error"], "INVALID_ARGUMENTS")
        self.assertIn("files_list_folder", out["message"])


class RegistryTests(unittest.TestCase):
    def test_outils_exposes_et_remplaces(self) -> None:
        names = {s.name for s in resolve_read_tools()}
        self.assertTrue(
            {"files_resolve_url", "files_list_folder", "files_search", "files_get_content"} <= names
        )
        self.assertIs(get_registry().get("files_search").fn, f.files_search)
        self.assertIs(get_registry().get("search_files").fn, f.files_search)
        self.assertIs(get_registry().get("files_get_content").fn, f.files_get_content)
        self.assertIn("files_list_folder", READ_TOOL_NAME_SET)

    def test_resultats_en_utf8(self) -> None:
        from ms_graph_mcp.server import _success_result

        self.assertIn("é", _success_result({"a": "é"}).content[0].text)


if __name__ == "__main__":
    unittest.main()
