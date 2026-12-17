"""Tests de mail_search avec dossiers personnels (intrabot_mail.py), exécutés au build de l'image.

Graph est simulé par un httpx.MockTransport : aucun appel réseau. Le faux Graph
sert un arbre de dossiers paginé (/me/mailFolders, …/childFolders) et répond à
$search par dossier ; comme le vrai (mesuré le 2026-12-14), /me/messages avec
$search ignore les Éléments supprimés.
    python -m unittest discover -s /tmp/tests -v
"""

from __future__ import annotations

import asyncio
import json
import re
import unicodedata
import unittest
import urllib.parse
from typing import Any
from unittest import mock

import httpx

import ms_graph_mcp  # noqa: F401  (enregistre les outils)
from ms_graph_mcp import email as upstream_email
from ms_graph_mcp import intrabot_mail as m
from ms_graph_mcp.allowlists import READ_TOOL_NAME_SET, resolve_read_tools
from ms_graph_mcp.tooling import get_registry

CTX = {"access_token": "tok"}
GRAPH = "https://graph.microsoft.com/v1.0"
SLIM_FIELDS = {
    "id",
    "subject",
    "from_email",
    "from_name",
    "date",
    "snippet",
    "importance",
    "flagged",
    "conversation_id",
    "web_link",
}
# Ids au format Graph (base64 : « = », « + », « / ») pour vérifier l'encodage du chemin.
ID_NOTIF = "AAMkADNotif+x/1AAA="
ID_BRUIT = "AAMkADBruit+y/2AAA="
ID_BUILDS = "AAMkADBuilds3AAA="
ID_INBOX = "AAMkADInbox4AAA="
ID_CLIENTS = "AAMkADClients5AAA="


def mail(mid: str, subject: str, day: int) -> dict:
    return {
        "id": mid,
        "subject": subject,
        "from": {"emailAddress": {"name": "GitHub", "address": "noreply@github.com"}},
        "toRecipients": [{"emailAddress": {"name": "Moi", "address": "moi@intrapole.fr"}}],
        "receivedDateTime": f"2026-12-{day:02d}T09:00:00Z",
        "bodyPreview": f"Aperçu {mid} " + "x" * 300,
        "importance": "normal",
        "flag": {"flagStatus": "notFlagged"},
        "conversationId": f"conv-{mid}",
        "webLink": f"https://outlook.office365.com/owa/?ItemID={mid}",
    }


class FakeMailbox:
    """Faux Graph : dossiers (pages de ``page_size``) et recherche $search par dossier."""

    def __init__(self, page_size: int = 2) -> None:
        self.page_size = page_size
        self.calls: list[httpx.Request] = []
        self.folders: dict[str, dict] = {}
        self.root: list[str] = []
        self.well_known: dict[str, str] = {}
        self.search_status: int | None = None

    def add(
        self,
        fid: str,
        name: str,
        parent: str | None = None,
        *,
        well_known: str = "",
        messages: tuple[dict, ...] = (),
    ) -> None:
        self.folders[fid] = {
            "id": fid,
            "displayName": name,
            "children": [],
            "messages": list(messages),
        }
        (self.folders[parent]["children"] if parent else self.root).append(fid)
        if well_known:
            self.well_known[well_known] = fid

    def _folder(self, raw_id: str) -> str | None:
        fid = urllib.parse.unquote(raw_id)
        fid = self.well_known.get(fid.lower(), fid)
        return fid if fid in self.folders else None

    def _page(self, ids: list[str], q: dict, raw_path: str) -> httpx.Response:
        skip = int(q.get("$skip", "0"))
        size = min(int(q.get("$top", "10")), self.page_size)
        chunk = [
            {"id": self.folders[i]["id"], "displayName": self.folders[i]["displayName"]}
            for i in ids[skip : skip + size]
        ]
        out: dict = {"value": chunk}
        if skip + size < len(ids):
            nq = dict(q, **{"$skip": str(skip + size)})
            out["@odata.nextLink"] = f"{GRAPH}{raw_path}?{m.odata_query(nq)}"
        return httpx.Response(200, json=out)

    def _search(self, messages: list[dict], q: dict) -> httpx.Response:
        if self.search_status:
            return httpx.Response(
                self.search_status,
                headers={"Retry-After": "3"},
                json={"error": {"code": "ErrorX", "message": "refusé"}},
            )
        term = q["$search"]
        assert term.startswith('"') and term.endswith('"'), term
        word = term[1:-1].lower()
        found = [x for x in messages if word in x["subject"].lower()]
        found.sort(key=lambda x: x["receivedDateTime"], reverse=True)
        return httpx.Response(200, json={"value": found[: int(q["$top"])]})

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.calls.append(request)
        raw_path = request.url.raw_path.decode().split("?", 1)[0].removeprefix("/v1.0")
        q = dict(urllib.parse.parse_qsl(request.url.query.decode()))
        if raw_path == "/me/mailFolders":
            return self._page(self.root, q, raw_path)
        if hit := re.fullmatch(r"/me/mailFolders/([^/]+)/(childFolders|messages)", raw_path):
            fid = self._folder(hit.group(1))
            if fid is None:
                return httpx.Response(
                    404, json={"error": {"code": "ErrorItemNotFound", "message": "nope"}}
                )
            if hit.group(2) == "childFolders":
                return self._page(self.folders[fid]["children"], q, raw_path)
            return self._search(self.folders[fid]["messages"], q)
        if raw_path == "/me/messages":
            deleted = self.well_known.get("deleteditems")
            pool = [x for fid, f in self.folders.items() if fid != deleted for x in f["messages"]]
            return self._search(pool, q)
        return httpx.Response(
            404, json={"error": {"code": "ResourceNotFound", "message": raw_path}}
        )

    def install(self) -> None:
        transport = httpx.MockTransport(self.handler)
        m._client = lambda **kw: httpx.AsyncClient(transport=transport, **kw)

    def paths(self) -> list[str]:
        return [c.url.raw_path.decode().split("?", 1)[0].removeprefix("/v1.0") for c in self.calls]


def mailbox(page_size: int = 2) -> FakeMailbox:
    """Boîte type : 7 dossiers de premier niveau (4 pages de 2), Notifications/Bruit en dernier."""
    box = FakeMailbox(page_size)
    box.add(
        ID_INBOX,
        "Boîte de réception",
        well_known="inbox",
        messages=(mail("in-1", "Alerte build inbox", 7), mail("in-2", "Facture", 8)),
    )
    box.add(ID_CLIENTS, "Clients", ID_INBOX, messages=(mail("cl-1", "Alerte client", 7),))
    box.add(
        "AAMkADSent=",
        "Éléments envoyés",
        well_known="sentitems",
        messages=(mail("se-1", "Alerte envoyée", 7),),
    )
    box.add(
        "AAMkADDrafts=",
        "Brouillons",
        well_known="drafts",
        messages=(mail("dr-1", "Alerte brouillon", 7),),
    )
    box.add(
        "AAMkADDeleted=",
        "Éléments supprimés",
        well_known="deleteditems",
        messages=(mail("de-1", "Alerte supprimée", 9),),
    )
    box.add(
        "AAMkADJunk=",
        "Courrier indésirable",
        well_known="junkemail",
        messages=(mail("ju-1", "Alerte spam", 7),),
    )
    box.add(
        "AAMkADArchive=",
        "Archives",
        well_known="archive",
        messages=(mail("ar-1", "Alerte archivée", 6),),
    )
    box.add(ID_NOTIF, "Notifications", messages=(mail("no-1", "Alerte parent", 7),))
    box.add(ID_BUILDS, "Builds", ID_NOTIF, messages=(mail("bu-1", "Alerte build", 7),))
    box.add(
        ID_BRUIT,
        "Bruit",
        ID_NOTIF,
        messages=tuple(mail(f"br-{d}", f"Alerte bruit {d}", d) for d in (5, 7, 6)),
    )
    return box


def run(coro):
    return asyncio.run(coro)


def search(query: str = "alerte", **kw) -> Any:
    return run(m.mail_search(m.SearchEmailsInput(query=query, **kw), CTX))


def query_of(request: httpx.Request) -> dict:
    return dict(urllib.parse.parse_qsl(request.url.query.decode()))


class KnownFolderTest(unittest.TestCase):
    def test_known_name_goes_straight_to_the_folder(self) -> None:
        box = mailbox()
        box.install()
        res = search(folder="archive")
        self.assertEqual([x["id"] for x in res], ["ar-1"])
        self.assertEqual(
            box.paths(), ["/me/mailFolders/archive/messages"]
        )  # aucune résolution de nom

    def test_known_name_ignores_case(self) -> None:
        box = mailbox()
        box.install()
        self.assertEqual([x["id"] for x in search(folder=" JunkEmail ")], ["ju-1"])
        self.assertEqual(box.paths(), ["/me/mailFolders/junkemail/messages"])

    def test_missing_known_folder_is_a_clean_not_found(self) -> None:
        box = mailbox()
        del box.well_known["archive"]
        box.install()
        res = search(folder="archive")
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertIn("archive", res["message"])


class FolderPathTest(unittest.TestCase):
    def test_two_level_path_follows_folder_pages(self) -> None:
        box = mailbox(page_size=2)
        box.install()
        res = search(folder="Notifications/Bruit", max_results=50)
        # Seulement les messages du sous-dossier, du plus récent au plus ancien.
        self.assertEqual([x["id"] for x in res], ["br-7", "br-6", "br-5"])
        for msg in res:
            self.assertEqual(set(msg), SLIM_FIELDS)
            self.assertLessEqual(len(msg["snippet"]), 250)
        paths = box.paths()
        # 7 dossiers de premier niveau en pages de 2 : 4 appels, puis les enfants, puis la recherche.
        self.assertEqual(len(box.root), 7)
        self.assertEqual(paths[:4], ["/me/mailFolders"] * 4)
        self.assertEqual(
            paths[4], "/me/mailFolders/" + urllib.parse.quote(ID_NOTIF, safe="") + "/childFolders"
        )
        self.assertEqual(len(paths), 4 + 1 + 1)  # Notifications n'a que 2 enfants : une page
        self.assertEqual(
            paths[-1], "/me/mailFolders/" + urllib.parse.quote(ID_BRUIT, safe="") + "/messages"
        )
        q = query_of(box.calls[-1])
        self.assertEqual(q["$search"], '"alerte"')
        self.assertEqual(q["$select"], upstream_email._SELECT)
        self.assertEqual(q["$top"], "50")
        self.assertEqual(query_of(box.calls[0])["$top"], str(m.FOLDER_PAGE_SIZE))
        for call in box.calls:
            self.assertNotIn("$filter", query_of(call))

    def test_single_custom_folder_name(self) -> None:
        mailbox().install()
        self.assertEqual([x["id"] for x in search(folder="Notifications")], ["no-1"])

    def test_known_name_as_first_segment(self) -> None:
        # Boîte en français : « inbox/Clients » passe par le nom connu de la boîte de réception.
        box = mailbox()
        box.install()
        self.assertEqual([x["id"] for x in search(folder="inbox/Clients")], ["cl-1"])
        self.assertIn("/me/mailFolders/inbox/childFolders", box.paths())

    def test_leading_and_trailing_slashes_are_ignored(self) -> None:
        mailbox().install()
        self.assertEqual(len(search(folder="/Notifications/Bruit/")), 3)

    def test_special_characters_in_folder_names(self) -> None:
        box = mailbox()
        box.add("AAMkADRnD=", "R&D 'Clients' #1 100%")
        box.add(
            "AAMkADFact=",
            "Factures + avoirs",
            "AAMkADRnD=",
            messages=(mail("fa-1", "Alerte facture", 7),),
        )
        box.install()
        res = search(folder="R&D 'Clients' #1 100%/Factures + avoirs")
        self.assertEqual([x["id"] for x in res], ["fa-1"])

    def test_top_level_name_containing_a_slash(self) -> None:
        box = mailbox()
        box.add("AAMkADProj=", "Projets/2026", messages=(mail("pr-1", "Alerte projet", 7),))
        box.install()
        self.assertEqual([x["id"] for x in search(folder="Projets/2026")], ["pr-1"])


class CaseTest(unittest.TestCase):
    def test_path_ignores_case(self) -> None:
        mailbox().install()
        self.assertEqual(
            [x["id"] for x in search(folder="notifications/BRUIT")], ["br-7", "br-6", "br-5"]
        )

    def test_accented_names_ignore_case_and_unicode_form(self) -> None:
        mailbox().install()
        self.assertEqual([x["id"] for x in search(folder="BOÎTE DE RÉCEPTION/clients")], ["cl-1"])
        nfd = unicodedata.normalize("NFD", "Boîte de réception/Clients")
        self.assertEqual([x["id"] for x in search(folder=nfd)], ["cl-1"])

    def test_exact_spelling_wins_over_case_variant(self) -> None:
        box = mailbox()
        box.add("AAMkADLow=", "bruit", ID_NOTIF, messages=(mail("lo-1", "Alerte minuscule", 7),))
        box.install()
        self.assertEqual([x["id"] for x in search(folder="Notifications/bruit")], ["lo-1"])
        self.assertEqual(
            [x["id"] for x in search(folder="Notifications/Bruit")], ["br-7", "br-6", "br-5"]
        )


class FolderNotFoundTest(unittest.TestCase):
    def test_unknown_top_level_folder_lists_available_folders(self) -> None:
        box = mailbox()
        box.install()
        res = search(folder="Inexistant")
        self.assertIsInstance(res, dict)
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertFalse(res["retryable"])
        self.assertEqual(
            res["available_folders"],
            [
                "Archives",
                "Boîte de réception",
                "Brouillons",
                "Courrier indésirable",
                "Notifications",
                "Éléments envoyés",
                "Éléments supprimés",
            ],
        )
        self.assertIn("« Inexistant »", res["message"])
        self.assertIn("« Notifications »", res["message"])
        self.assertNotIn("available_subfolders", res)
        self.assertFalse(
            any(p.endswith("/messages") for p in box.paths())
        )  # pas de recherche lancée

    def test_unknown_subfolder_lists_its_siblings(self) -> None:
        mailbox().install()
        res = search(folder="Notifications/Inconnu")
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertEqual(res["available_subfolders"], ["Bruit", "Builds"])
        self.assertIn("« Notifications » n'a pas de sous-dossier « Inconnu »", res["message"])
        self.assertIn("Notifications", res["available_folders"])

    def test_through_the_registry_like_an_mcp_call(self) -> None:
        mailbox().install()
        res = run(
            get_registry().call(
                "mail_search", json.dumps({"query": "alerte", "folder": "Nope/Bruit"}), CTX
            )
        )
        self.assertEqual(res["error"], "NOT_FOUND")
        json.dumps(res)  # sérialisable tel quel par server.py

    def test_empty_folder_is_refused(self) -> None:
        mailbox().install()
        self.assertEqual(search(folder=" / ")["error"], "INVALID_ARGUMENTS")


class GraphErrorTest(unittest.TestCase):
    def test_bad_query_is_a_structured_error(self) -> None:
        box = mailbox()
        box.search_status = 400
        box.install()
        res = search(folder="Notifications/Bruit")
        self.assertEqual((res["error"], res["status_code"]), ("UPSTREAM_ERROR", 400))

    def test_throttling_is_reported(self) -> None:
        box = mailbox()
        box.search_status = 429
        box.install()
        self.assertEqual(search(folder="inbox")["error"], "THROTTLED")


class BackwardCompatTest(unittest.TestCase):
    """inbox, sentitems, drafts, deleteditems, junkemail et all : même requête Graph et même
    sortie que le mail_search d'origine (ms_graph_mcp.email), exécuté sur le même faux Graph."""

    def upstream(self, box: FakeMailbox, **kw) -> list[dict]:
        real = httpx.AsyncClient
        transport = httpx.MockTransport(box.handler)
        with mock.patch.object(httpx, "AsyncClient", lambda **k: real(transport=transport, **k)):
            return run(
                upstream_email.mail_search(
                    upstream_email.SearchEmailsInput(query="alerte", **kw), CTX
                )
            )

    def test_same_request_and_output_as_upstream(self) -> None:
        cases = [
            {},
            {"folder": "inbox"},
            {"folder": "Inbox"},
            {"folder": "sentitems"},
            {"folder": "drafts"},
            {"folder": "deleteditems"},
            {"folder": "junkemail"},
            {"folder": "all"},
            {"folder": "ALL"},
            {"folder": "all", "max_results": 3},
            {"folder": "all", "max_results": 80},
        ]
        for kw in cases:
            with self.subTest(**kw):
                box = mailbox()
                expected = self.upstream(box, **kw)
                (old,) = box.calls
                box.calls.clear()
                box.install()
                got = search(**kw)
                (new,) = box.calls  # toujours un seul appel Graph, comme l'original
                self.assertEqual(got, expected)
                self.assertEqual(new.url.path, old.url.path)
                self.assertEqual(query_of(new), query_of(old))
                self.assertTrue(expected)

    def test_all_searches_the_whole_mailbox(self) -> None:
        box = mailbox()
        box.install()
        ids = {x["id"] for x in search(folder="all", max_results=50)}
        self.assertEqual(box.paths(), ["/me/messages"])
        self.assertIn("br-7", ids)  # sous-dossiers compris
        self.assertNotIn("de-1", ids)  # comme le vrai Graph : pas les Éléments supprimés

    def test_same_input_schema_as_upstream(self) -> None:
        old = upstream_email.SearchEmailsInput.model_json_schema()
        new = m.SearchEmailsInput.model_json_schema()
        self.assertEqual(list(new["properties"]), list(old["properties"]))
        self.assertEqual(new.get("required"), old.get("required"))
        for name, prop in old["properties"].items():
            self.assertEqual(new["properties"][name].get("type"), prop.get("type"))
            self.assertEqual(new["properties"][name].get("default"), prop.get("default"))


class RegistryTest(unittest.TestCase):
    def test_mail_search_replaced_and_exposed(self) -> None:
        reg = get_registry()
        for name in ("mail_search", "search_emails"):
            self.assertEqual(reg.get(name).fn.__module__, "ms_graph_mcp.intrabot_mail")
        self.assertIn("mail_search", READ_TOOL_NAME_SET)
        spec = next(s for s in resolve_read_tools() if s.name == "mail_search")
        self.assertIn("'Parent/Child'", spec.description)
        for known in ("archive", "junkemail", "deleteditems", "sentitems", "drafts"):
            self.assertIn(known, spec.description)
        self.assertIn("'Parent/Child'", spec.parameters["properties"]["folder"]["description"])


if __name__ == "__main__":
    unittest.main()
