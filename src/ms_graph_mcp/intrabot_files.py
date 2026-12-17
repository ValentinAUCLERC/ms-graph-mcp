"""Outils fichiers OneDrive/SharePoint ajoutés ou corrigés par Intrabot.

Copié dans le package ``ms_graph_mcp`` au build de l'image (voir
``patch-files-tools.py``) et importé APRÈS ``ms_graph_mcp.files`` : les
``@tool`` de même nom remplacent ceux d'origine dans le registre.

Pourquoi :
- ``files_search`` d'origine appelle ``/me/drive/root/search`` = le OneDrive
  personnel uniquement, alors que sa description promet SharePoint. Les
  dossiers SharePoint (ex. Growth Engine) n'étaient jamais trouvés.
- Aucun outil ne résolvait une URL collée par l'utilisateur ni ne listait un
  dossier : le modèle devait deviner par recherche de mots-clés.
- ``files_get_content`` tronquait sans le dire, sans offset, et renvoyait
  « Binary file » pour les .docx/.pptx/.xlsx.

Toutes les requêtes Graph passent par ``_http`` pour pouvoir être simulées
dans les tests (``tests/test_intrabot_files.py``).
"""

from __future__ import annotations

import base64
import io
import json
import re
import urllib.parse
import zipfile
from typing import Any
from xml.etree import ElementTree as ET

import httpx
from pydantic import BaseModel, Field

from ms_graph_mcp.config import get_config
from ms_graph_mcp.errors import invalid_arguments, not_found, throttled, upstream_error
from ms_graph_mcp.tooling import READ_ONLY, tool

GRAPH = "https://graph.microsoft.com/v1.0"
_ITEM_SELECT = (
    "id,name,webUrl,size,file,folder,parentReference,lastModifiedDateTime,lastModifiedBy,package"
)
_MAX_DOWNLOAD_BYTES = 25 * 1024 * 1024
_TEXT_EXTENSIONS = {
    "txt",
    "md",
    "markdown",
    "csv",
    "tsv",
    "json",
    "xml",
    "html",
    "htm",
    "yaml",
    "yml",
    "log",
    "ini",
    "conf",
    "sql",
    "js",
    "ts",
    "py",
    "php",
    "css",
    "rtf",
    "vtt",
    "srt",
}
_OFFICE_EXTENSIONS = {"docx", "docm", "pptx", "pptm", "xlsx", "xlsm"}


# ── HTTP ─────────────────────────────────────────────────────────────────────


def _client(**kwargs: Any) -> httpx.AsyncClient:
    """Point d'injection des tests (remplacé par un client MockTransport)."""
    return httpx.AsyncClient(verify=not get_config().disable_ssl_verify, **kwargs)


class GraphHttpError(Exception):
    def __init__(self, status: int, detail: str = "", retry_after: float | None = None):
        super().__init__(f"HTTP {status} {detail}")
        self.status = status
        self.detail = detail
        self.retry_after = retry_after


async def _http(
    token: str,
    method: str,
    path_or_url: str,
    *,
    params: dict | None = None,
    body: dict | None = None,
    raw: bool = False,
) -> Any:
    url = path_or_url if path_or_url.startswith("https://") else f"{GRAPH}{path_or_url}"
    if not url.startswith(f"{GRAPH}/"):
        # Le token délégué ne doit jamais partir ailleurs que vers Graph.
        raise ValueError(f"URL hors Graph refusée : {url!r}")
    headers = {"Authorization": f"Bearer {token}", "Accept": "*/*" if raw else "application/json"}
    # follow_redirects : /content répond 302 vers une URL de téléchargement
    # pré-signée ; httpx retire Authorization quand l'hôte change.
    async with _client(timeout=httpx.Timeout(60.0), follow_redirects=True) as client:
        resp = await client.request(method, url, params=params, json=body, headers=headers)
    if not resp.is_success:
        detail = ""
        try:
            detail = (resp.json().get("error") or {}).get("message", "")
        except ValueError:
            detail = resp.text[:200]
        retry_after = resp.headers.get("Retry-After")
        raise GraphHttpError(
            resp.status_code,
            detail,
            float(retry_after) if retry_after and retry_after.isdigit() else None,
        )
    if raw:
        return resp
    return resp.json() if resp.content else {}


def _error(exc: GraphHttpError, what: str) -> dict:
    if exc.status == 404:
        return not_found(what)
    if exc.status == 403:
        return {
            "error": "ACCESS_DENIED",
            "retryable": False,
            "message": (
                f"{what} : accès refusé par Microsoft 365 (HTTP 403). L'utilisateur n'a pas les "
                "droits sur cet élément, ou c'est un contenu (ex. page Loop) que Graph refuse en "
                "délégué. Ne pas réessayer : demander à l'utilisateur de vérifier son accès ou "
                "de copier le contenu."
            ),
        }
    if exc.status == 429:
        return throttled(retry_after=exc.retry_after)
    return upstream_error(exc.status, exc.detail)


# ── Mise en forme ────────────────────────────────────────────────────────────


def _kind(item: dict) -> str:
    if item.get("folder") is not None:
        return "folder"
    if item.get("file") is not None:
        return "file"
    # Les résultats de Microsoft Search n'ont pas toujours les facettes file/folder.
    return "unknown"


def _slim(item: dict) -> dict:
    parent = item.get("parentReference") or {}
    out: dict[str, Any] = {
        "id": item.get("id", ""),
        "drive_id": parent.get("driveId", ""),
        "name": item.get("name", ""),
        "type": _kind(item),
        "url": item.get("webUrl", ""),
        "last_modified": item.get("lastModifiedDateTime", ""),
    }
    if item.get("folder") is not None:
        out["child_count"] = (item.get("folder") or {}).get("childCount")
    elif item.get("size") is not None:
        out["size_kb"] = round((item.get("size") or 0) / 1024, 1)
    if by := ((item.get("lastModifiedBy") or {}).get("user") or {}).get("displayName"):
        out["modified_by"] = by
    if path := parent.get("path"):
        # "/drives/{id}/root:/Growth Engine/03_EVENTSOFT" → "Growth Engine/03_EVENTSOFT"
        out["folder_path"] = path.split("root:", 1)[-1].lstrip("/")
    return out


async def _children(token: str, drive_id: str, item_id: str, limit: int) -> tuple[list[dict], bool]:
    items: list[dict] = []
    page = await _http(
        token,
        "GET",
        f"/drives/{drive_id}/items/{item_id}/children",
        params={"$select": _ITEM_SELECT, "$top": min(limit, 200)},
    )
    items.extend(page.get("value") or [])
    next_link = page.get("@odata.nextLink")
    while next_link and len(items) < limit:
        page = await _http(token, "GET", next_link)
        items.extend(page.get("value") or [])
        next_link = page.get("@odata.nextLink")
    truncated = bool(next_link) or len(items) > limit
    items.sort(key=lambda i: (i.get("folder") is None, (i.get("name") or "").lower()))
    return [_slim(i) for i in items[:limit]], truncated


# ── files_search (remplace l'original, limité au OneDrive perso) ────────────


class SearchFilesInput(BaseModel):
    query: str = Field(
        description=(
            "Mots-clés, nom de fichier ou de dossier. KQL accepté "
            "(ex. 'budget filetype:xlsx', 'path:\"https://…/sites/Marketing\"')."
        )
    )
    max_results: int = Field(15, ge=1, le=25, description="Nombre maximum de résultats (1-25)")


_FILENAME_RE = re.compile(r"^[^\s\"]+\.[A-Za-z0-9]{1,5}$")


async def _search(token: str, query: str, size: int) -> list[dict]:
    body = {
        "requests": [
            {
                "entityTypes": ["driveItem"],
                "query": {"queryString": query},
                "from": 0,
                "size": size,
            }
        ]
    }
    data = await _http(token, "POST", "/search/query", body=body)
    hits: list[dict] = []
    for response in data.get("value") or []:
        for container in response.get("hitsContainers") or []:
            for hit in container.get("hits") or []:
                resource = hit.get("resource") or {}
                slim = _slim(resource)
                if summary := (hit.get("summary") or "").strip():
                    slim["excerpt"] = re.sub(r"</?c0>|<ddd/>", "", summary)[:300]
                hits.append(slim)
    return hits


@tool(
    description=(
        "Search files AND folders across everything the signed-in user can open: their "
        "OneDrive, SharePoint sites and Teams files (Microsoft Search, security-trimmed). "
        "Returns id, drive_id, type (file/folder/unknown), name, url, folder_path and an excerpt. "
        "An exact file name such as 'Positionnement_EventSoft.txt' is matched by name. If the "
        "user pasted a SharePoint/OneDrive/Loop link, call files_resolve_url instead of "
        "searching. Then use files_list_folder for a folder or files_get_content for a file. "
        "Requires Files.Read.All and Sites.Read.All."
    ),
    annotations=READ_ONLY,
    aliases=("search_files",),
)
async def files_search(params: SearchFilesInput, context: dict) -> dict:
    token = context["access_token"]
    query = params.query.strip()
    if not query:
        return invalid_arguments("query est vide.")
    attempts = [query]
    if _FILENAME_RE.match(query):
        # Le tokenizer de Microsoft Search ne retrouve pas « a_b.txt » tel quel.
        attempts = [f'filename:"{query}"', query]
    if re.search(r"[_\-.]", query) and ":" not in query:
        attempts.append(re.sub(r"[_\-.]+", " ", query).strip())
    try:
        for attempt in dict.fromkeys(attempts):
            hits = await _search(token, attempt, params.max_results)
            if hits:
                return {"query_used": attempt, "returned": len(hits), "results": hits}
    except GraphHttpError as exc:
        return _error(exc, "La recherche de fichiers")
    return {
        "query_used": attempts[-1],
        "returned": 0,
        "results": [],
        "hint": (
            "Aucun résultat. Essayer un mot plus court ou distinctif (nom du dossier parent), "
            "ou demander le lien SharePoint et utiliser files_resolve_url."
        ),
    }


# ── files_resolve_url ────────────────────────────────────────────────────────


class ResolveUrlInput(BaseModel):
    url: str = Field(
        description=(
            "URL SharePoint/OneDrive/Loop telle que collée par l'utilisateur : vue de dossier "
            "(…/Forms/AllItems.aspx?id=…), lien de partage (…/:w:/s/…), lien direct vers un "
            "fichier, Doc.aspx, ou loop.cloud.microsoft/p/…"
        )
    )
    max_children: int = Field(
        50, ge=0, le=200, description="Si c'est un dossier : nombre maximum d'éléments listés"
    )


def _b64decode(value: str) -> str:
    return base64.urlsafe_b64decode(value + "=" * (-len(value) % 4)).decode("utf-8")


def _share_id(url: str) -> str:
    return "u!" + base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")


def _loop_ids(url: str) -> tuple[str, str] | None:
    """loop.cloud.microsoft/p/<b64 {u: …?nav=<b64 d=…&f=…>}> → (drive_id, item_id)."""
    parsed = urllib.parse.urlparse(url)
    if not parsed.netloc.endswith("loop.cloud.microsoft"):
        return None
    match = re.match(r"^/(?:p|join)/([A-Za-z0-9_\-=]+)", parsed.path)
    if not match:
        return None
    try:
        inner = json.loads(_b64decode(match.group(1))).get("u", "")
        nav = urllib.parse.parse_qs(urllib.parse.urlparse(inner).query).get("nav", [""])[0]
        ids = urllib.parse.parse_qs(_b64decode(nav))
        return ids["d"][0], ids["f"][0]
    except (ValueError, KeyError, IndexError):
        return None


def _server_relative_path(parsed: urllib.parse.ParseResult) -> str | None:
    """Chemin serveur de l'élément visé par une URL SharePoint, quand il est lisible.

    - vue de bibliothèque : paramètre ``id=`` (…/Forms/AllItems.aspx?id=/sites/x/Shared Documents/a)
    - vue racine sans id : tout ce qui précède ``/Forms/``
    - lien ``/:x:/r/sites/…`` : le chemin après le préfixe
    - lien direct : le chemin lui-même (hors ``/_layouts/`` et liens de partage ``/:x:/s/``)
    """
    query = urllib.parse.parse_qs(parsed.query)
    if query.get("id"):
        return query["id"][0]
    path = urllib.parse.unquote(parsed.path)
    if "/Forms/" in path:
        return path.split("/Forms/", 1)[0]
    if match := re.match(r"^/:[a-z]:/r(/.*)$", path):
        return match.group(1)
    if path.startswith("/_layouts/") or re.match(r"^/:[a-z]:/", path):
        return None
    if "/_layouts/" in path:
        return None
    return path if path and path != "/" else None


def _site_path(server_path: str) -> str:
    parts = [p for p in server_path.split("/") if p]
    if len(parts) >= 2 and parts[0].lower() in {"sites", "teams", "personal"}:
        return f"/{parts[0]}/{parts[1]}"
    return ""


async def _resolve_by_path(token: str, host: str, server_path: str) -> dict:
    """Site → bibliothèque dont la webUrl préfixe le chemin → item par chemin relatif."""
    site_path = _site_path(server_path)
    site = await _http(
        token,
        "GET",
        f"/sites/{host}:{urllib.parse.quote(site_path)}" if site_path else f"/sites/{host}",
        params={"$select": "id,webUrl"},
    )
    drives = await _http(
        token, "GET", f"/sites/{site['id']}/drives", params={"$select": "id,name,webUrl"}
    )
    target = f"https://{host}{server_path}".rstrip("/").lower()
    best: tuple[int, dict] | None = None
    for drive in drives.get("value") or []:
        prefix = urllib.parse.unquote(drive.get("webUrl") or "").rstrip("/").lower()
        if prefix and (target == prefix or target.startswith(prefix + "/")):
            if best is None or len(prefix) > best[0]:
                best = (len(prefix), drive)
    if best is None:
        raise GraphHttpError(404, "bibliothèque introuvable pour ce chemin")
    # target est en minuscules pour la comparaison : découper l'URL d'origine.
    rest = f"https://{host}{server_path}".rstrip("/")[best[0] :].strip("/")
    drive_id = best[1]["id"]
    path = f"/drives/{drive_id}/root" + (f":/{urllib.parse.quote(rest)}" if rest else "")
    return await _http(token, "GET", path, params={"$select": _ITEM_SELECT})


@tool(
    description=(
        "Open a SharePoint, OneDrive or Loop link pasted by the user and return the exact item "
        "it points to (id, drive_id, type, name, url). For a folder (e.g. a library view "
        ".../Forms/AllItems.aspx?id=...), also lists its content, folders first. Always use "
        "this first when the user gives a link, instead of searching by name. Next: "
        "files_get_content(drive_id, id) to read a file, files_list_folder to open a subfolder. "
        "Requires Files.Read.All and Sites.Read.All."
    ),
    annotations=READ_ONLY,
)
async def files_resolve_url(params: ResolveUrlInput, context: dict) -> dict:
    token = context["access_token"]
    url = params.url.strip().strip("<>")
    parsed = urllib.parse.urlparse(url)
    if parsed.scheme != "https" or not parsed.netloc:
        return invalid_arguments("url doit être une URL https complète.")
    host = parsed.netloc.lower()

    item: dict | None = None
    method = ""
    errors: list[GraphHttpError] = []

    if loop := _loop_ids(url):
        try:
            item = await _http(
                token, "GET", f"/drives/{loop[0]}/items/{loop[1]}", params={"$select": _ITEM_SELECT}
            )
            method = "loop"
        except GraphHttpError as exc:
            return _error(exc, "La page Loop")
    elif not host.endswith(".sharepoint.com"):
        return invalid_arguments(
            "Seules les URL *.sharepoint.com (SharePoint, OneDrive, Teams) et "
            "loop.cloud.microsoft sont prises en charge."
        )
    else:
        server_path = _server_relative_path(parsed)
        candidates: list[str] = []
        if server_path:
            candidates.append(f"https://{host}{urllib.parse.quote(server_path)}")
        candidates.append(url)  # lien de partage, Doc.aspx… : /shares sait les lire
        for candidate in dict.fromkeys(candidates):
            try:
                # Pas de « Prefer: redeemSharingLink » : on lit avec les droits
                # existants de l'utilisateur, on n'en acquiert pas via le lien.
                item = await _http(
                    token,
                    "GET",
                    f"/shares/{_share_id(candidate)}/driveItem",
                    params={"$select": _ITEM_SELECT},
                )
                method = "shares"
                break
            except GraphHttpError as exc:
                errors.append(exc)
        if item is None and server_path:
            try:
                item = await _resolve_by_path(token, host, server_path)
                method = "path"
            except GraphHttpError as exc:
                errors.append(exc)
        if item is None and (name := urllib.parse.parse_qs(parsed.query).get("file", [""])[0]):
            # Doc.aspx?sourcedoc={guid}&file=X.docx : repli sur une recherche par nom.
            try:
                hits = await _search(token, f'filename:"{name}"', 5)
            except GraphHttpError as exc:
                return _error(exc, "La recherche du fichier")
            if hits:
                return {
                    "resolved": False,
                    "candidates": hits,
                    "hint": "Lien non résolu directement ; fichiers portant ce nom trouvés.",
                }

    if item is None:
        if any(e.status == 403 for e in errors):
            return _error(GraphHttpError(403), "L'élément pointé par ce lien")
        if any(e.status == 429 for e in errors):
            return _error(next(e for e in errors if e.status == 429), "Le lien")
        return not_found("L'élément pointé par ce lien")

    result: dict[str, Any] = {"resolved": True, "method": method, "item": _slim(item)}
    if item.get("folder") is not None and params.max_children:
        drive_id = (item.get("parentReference") or {}).get("driveId", "")
        try:
            children, truncated = await _children(token, drive_id, item["id"], params.max_children)
        except GraphHttpError as exc:
            result["children_error"] = _error(exc, "Le contenu du dossier")
        else:
            result["children"] = children
            result["children_truncated"] = truncated
    return result


# ── files_list_folder ────────────────────────────────────────────────────────


class ListFolderInput(BaseModel):
    drive_id: str = Field(
        description="drive_id du dossier (fourni par files_resolve_url ou files_search)"
    )
    item_id: str = Field(description="id du dossier")
    max_results: int = Field(100, ge=1, le=500, description="Nombre maximum d'éléments")


@tool(
    description=(
        "List the files and subfolders of a OneDrive/SharePoint folder, folders first, with "
        "id, type, size, last modified date and author. Use the drive_id and id returned by "
        "files_resolve_url or files_search. Read a file with files_get_content. "
        "Requires Files.Read.All."
    ),
    annotations=READ_ONLY,
)
async def files_list_folder(params: ListFolderInput, context: dict) -> dict:
    token = context["access_token"]
    try:
        children, truncated = await _children(
            token, params.drive_id, params.item_id, params.max_results
        )
    except GraphHttpError as exc:
        if exc.status == 400:
            return invalid_arguments(
                "Cet élément n'est pas un dossier, ou les identifiants sont invalides."
            )
        return _error(exc, "Le dossier")
    return {"returned": len(children), "truncated": truncated, "children": children}


# ── files_get_content (remplace l'original : offset + Office) ───────────────


class GetFileContentInput(BaseModel):
    drive_id: str = Field(description="drive_id du fichier")
    item_id: str = Field(description="id du fichier")
    offset: int = Field(0, ge=0, description="Position (en caractères) où reprendre la lecture")
    max_chars: int = Field(12000, ge=500, le=20000, description="Nombre de caractères à renvoyer")


def _xml_texts(
    data: bytes, para_tag: str, text_tag: str, extra: dict[str, str] | None = None
) -> list[str]:
    root = ET.fromstring(data)
    lines: list[str] = []
    for para in root.iter(para_tag):
        parts: list[str] = []
        for node in para.iter():
            if node.tag == text_tag and node.text:
                parts.append(node.text)
            elif extra and node.tag in extra:
                parts.append(extra[node.tag])
        line = "".join(parts).strip()
        if line:
            lines.append(line)
    return lines


def _natural(name: str) -> int:
    match = re.search(r"(\d+)\.xml$", name)
    return int(match.group(1)) if match else 0


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def extract_office_text(data: bytes, ext: str) -> str:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        names = zf.namelist()
        if ext.startswith("doc"):
            return "\n".join(
                _xml_texts(
                    zf.read("word/document.xml"),
                    f"{W}p",
                    f"{W}t",
                    {f"{W}tab": "\t", f"{W}br": "\n"},
                )
            )
        if ext.startswith("ppt"):
            slides = sorted(
                (n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)), key=_natural
            )
            blocks = []
            for i, name in enumerate(slides, 1):
                lines = _xml_texts(zf.read(name), f"{A}p", f"{A}t")
                blocks.append(f"--- Diapositive {i} ---\n" + "\n".join(lines))
            return "\n\n".join(blocks)
        # xlsx
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            for si in ET.fromstring(zf.read("xl/sharedStrings.xml")).iter(f"{S}si"):
                shared.append("".join(t.text or "" for t in si.iter(f"{S}t")))
        sheet_names = (
            [s.get("name", "") for s in ET.fromstring(zf.read("xl/workbook.xml")).iter(f"{S}sheet")]
            if "xl/workbook.xml" in names
            else []
        )
        sheets = sorted(
            (n for n in names if re.match(r"xl/worksheets/sheet\d+\.xml$", n)), key=_natural
        )
        blocks = []
        for i, name in enumerate(sheets):
            rows = []
            for row in ET.fromstring(zf.read(name)).iter(f"{S}row"):
                cells = []
                for c in row.iter(f"{S}c"):
                    value = ""
                    v = c.find(f"{S}v")
                    if c.get("t") == "s" and v is not None and v.text:
                        idx = int(v.text)
                        value = shared[idx] if idx < len(shared) else ""
                    elif c.get("t") == "inlineStr":
                        value = "".join(t.text or "" for t in c.iter(f"{S}t"))
                    elif v is not None and v.text:
                        value = v.text
                    cells.append(value)
                if any(cells):
                    rows.append("\t".join(cells).rstrip("\t"))
            title = sheet_names[i] if i < len(sheet_names) else f"Feuille {i + 1}"
            blocks.append(f"--- Feuille « {title} » ---\n" + "\n".join(rows))
        return "\n\n".join(blocks)


def _decode_text(data: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


@tool(
    description=(
        "Read the text of a OneDrive/SharePoint file by drive_id + id (from files_resolve_url, "
        "files_list_folder or files_search). Supports text files (txt, md, csv, json…) and Word, "
        "PowerPoint and Excel (docx, pptx, xlsx). Long files are returned in chunks: when "
        "'truncated' is true, call again with offset=next_offset to read the rest before "
        "summarising the whole document. PDF and Loop pages are not extracted. "
        "Requires Files.Read.All."
    ),
    annotations=READ_ONLY,
    aliases=("get_file_content",),
)
async def files_get_content(params: GetFileContentInput, context: dict) -> dict:
    token = context["access_token"]
    base = f"/drives/{params.drive_id}/items/{params.item_id}"
    try:
        meta = await _http(token, "GET", base, params={"$select": _ITEM_SELECT})
    except GraphHttpError as exc:
        return _error(exc, "Le fichier")
    info: dict[str, Any] = {
        "name": meta.get("name", ""),
        "url": meta.get("webUrl", ""),
        "size_kb": round((meta.get("size") or 0) / 1024, 1),
        "last_modified": meta.get("lastModifiedDateTime", ""),
    }
    if meta.get("folder") is not None:
        return invalid_arguments(
            "Cet élément est un dossier : utiliser files_list_folder avec ce drive_id et cet id.",
            **info,
        )
    name = meta.get("name") or ""
    ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    mime = ((meta.get("file") or {}).get("mimeType") or "").lower()
    is_text = ext in _TEXT_EXTENSIONS or mime.startswith("text/") or "json" in mime
    if not is_text and ext not in _OFFICE_EXTENSIONS:
        reason = (
            "les pages Loop ne sont pas lisibles via Graph en délégué"
            if ext == "loop"
            else f"l'extraction de texte n'est pas disponible pour le format « {ext or mime or 'inconnu'} »"
        )
        return {
            **info,
            "content": None,
            "unsupported": True,
            "message": f"Contenu non lu : {reason}. Proposer à l'utilisateur d'ouvrir le lien.",
        }
    if (meta.get("size") or 0) > _MAX_DOWNLOAD_BYTES:
        return {
            **info,
            "content": None,
            "unsupported": True,
            "message": "Fichier trop volumineux pour être lu ici (> 25 Mo).",
        }

    try:
        resp = await _http(token, "GET", f"{base}/content", raw=True)
    except GraphHttpError as exc:
        return _error(exc, "Le contenu du fichier")
    try:
        text = (
            extract_office_text(resp.content, ext)
            if ext in _OFFICE_EXTENSIONS
            else _decode_text(resp.content)
        )
    except (zipfile.BadZipFile, KeyError, ET.ParseError):
        return {
            **info,
            "content": None,
            "unsupported": True,
            "message": "Le fichier Office est illisible (protégé ou corrompu).",
        }

    total = len(text)
    start = min(params.offset, total)
    chunk = text[start : start + params.max_chars]
    end = start + len(chunk)
    info.update(
        {
            "total_chars": total,
            "offset": start,
            "returned_chars": len(chunk),
            "truncated": end < total,
            "next_offset": end if end < total else None,
            "content": chunk,
        }
    )
    if end < total:
        info["hint"] = f"Lu {end}/{total} caractères : rappeler avec offset={end} pour la suite."
    return info


__all__ = ["files_search", "files_resolve_url", "files_list_folder", "files_get_content"]
