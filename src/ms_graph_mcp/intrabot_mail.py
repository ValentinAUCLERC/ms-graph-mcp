"""Outils mail d'Intrabot : mail_get_thread, mail_list_flagged, mail_search corrigés, mail_move ajouté.

Copié dans le package ``ms_graph_mcp`` au build de l'image (voir
``patch-mail-tools.py``) et importé APRÈS ``ms_graph_mcp.email`` : les ``@tool``
de même nom remplacent ceux d'origine dans le registre.

Pourquoi (ms_graph_mcp 0.3.0, bug amont nitin27may/ms-graph-mcp#71) :
- ``mail_get_thread`` et ``mail_list_flagged`` échouaient sur 100 % des appels :
  Graph répond 400 ``InefficientFilter`` quand ``$orderby`` porte sur une
  propriété absente de ``$filter`` (ici ``receivedDateTime``). Forme acceptée,
  vérifiée sur la boîte de Valentin : ``receivedDateTime ge 1900-01-01T00:00:00Z
  and <filtre>`` avec le même ``$orderby`` (tri et ``$top`` faits par Graph).
- le corps renvoyé était le HTML brut coupé à 3 000 caractères : surtout du
  style, et chaque réponse recopiait tout le fil cité. On demande le texte
  (``Prefer: outlook.body-content-type="text"``) et ``uniqueBody`` (la partie
  nouvelle du message), sauf pour un transfert dont le message d'origine n'est
  souvent pas dans le fil.
- un long fil dépassait la limite de 30k d'Intrabot : il part en pages
  (``offset`` / ``next_offset``).
- ``mail_search`` ne cherchait que dans inbox, sentitems, drafts, deleteditems,
  junkemail ou all : il accepte aussi les autres noms connus de Graph (archive…),
  un dossier personnel par son nom et un sous-dossier par son chemin
  « Parent/Enfant ». Même requête, mêmes champs de sortie qu'avant pour les
  dossiers que l'original acceptait.
- ``mail_move`` (absent de l'amont) range 1 à 20 messages dans un dossier désigné
  comme pour ``mail_search`` (nom connu, nom, chemin « Parent/Enfant »), avec
  ``POST /me/messages/{id}/move`` (Mail.ReadWrite, déjà dans les droits du
  connecteur). Outil d'écriture (liste WRITE_TOOL_NAMES), jamais une suppression :
  Éléments supprimés et Éléments récupérables sont refusés comme destination.

Toutes les requêtes Graph passent par ``_client`` pour pouvoir être simulées dans
les tests (``tests/test_intrabot_mail.py``, ``tests/test_intrabot_mail_search.py``,
``tests/test_intrabot_mail_move.py``).
"""

from __future__ import annotations

import json
import re
import time
import unicodedata
import urllib.parse
from typing import Any

import httpx
from pydantic import BaseModel, Field, field_validator

from ms_graph_mcp.config import get_config
from ms_graph_mcp.email import _SELECT, _slim_msg
from ms_graph_mcp.errors import invalid_arguments, not_found, throttled, upstream_error
from ms_graph_mcp.odata import escape_odata_string, validate_graph_id
from ms_graph_mcp.tooling import READ_ONLY, WRITE_UPDATE, tool

GRAPH = "https://graph.microsoft.com/v1.0"
# Préfixe de filtre qui rend $orderby=receivedDateTime acceptable pour Graph.
ANY_DATE = "receivedDateTime ge 1900-01-01T00:00:00Z"
PREFER_TEXT = 'outlook.body-content-type="text"'
_THREAD_SELECT = (
    "id,subject,from,toRecipients,ccRecipients,receivedDateTime,hasAttachments,"
    "conversationId,webLink,uniqueBody,body"
)
# Au-delà, le fil est tronqué (signalé dans le résultat).
MAX_THREAD_MESSAGES = 200
# Corps d'un message au-delà duquel on coupe (signatures, avis automatiques…).
MESSAGE_MAX_CHARS = 6_000
# Taille maximale d'une page sérialisée : sous la coupe à 30k d'Intrabot,
# avec la marge de la note de pagination.
PAGE_MAX_CHARS = 26_000
_FORWARD_RE = re.compile(r"^\s*(tr|fw|fwd|wg)\s*:", re.IGNORECASE)
# Avertissement anti-hameçonnage que Microsoft insère en tête des mails externes.
_FIRST_CONTACT_RE = re.compile(
    r"^\s*(Vous n['’]obtenez pas souvent d['’]e-mail [^\n]*?Pourquoi c['’]est important"
    r"|You don['’]t often get email from [^\n]*?Learn why this is important)\s*",
    re.IGNORECASE,
)
_CID_RE = re.compile(r"\[cid:[^\]\s]*\]")
# Liens réécrits par Defender (« texte<https://xx.safelinks.protection.outlook.com/?url=…> »).
_SAFELINK_RE = re.compile(
    r"<https://[a-z0-9]+\.safelinks\.protection\.outlook\.com/\?url=([^&>\s]+)[^>\s]*>"
)
# « url<url> » et « adresse<mailto:adresse> » : la version texte d'Outlook double chaque lien.
_DOUBLED_LINK_RE = re.compile(r"(\S{1,500})<(?:mailto:)?\1>")


# ── HTTP ─────────────────────────────────────────────────────────────────────


def _client(**kwargs: Any) -> httpx.AsyncClient:
    """Point d'injection des tests (remplacé par un client MockTransport)."""
    return httpx.AsyncClient(verify=not get_config().disable_ssl_verify, **kwargs)


class GraphError(Exception):
    def __init__(
        self, status: int, code: str = "", message: str = "", retry_after: float | None = None
    ):
        super().__init__(f"HTTP {status} {code} {message}".strip())
        self.status = status
        self.code = code
        self.message = message
        self.retry_after = retry_after


def odata_query(params: dict[str, Any]) -> str:
    """Query string OData construite à la main : ``$`` littéral, espace en %20.

    httpx (``params=``) encode ``$`` en %24 et l'espace en « + », que Graph ne lit
    pas toujours comme un espace dans ``$filter``.
    """
    return "&".join(f"{k}={urllib.parse.quote(str(v), safe=chr(39))}" for k, v in params.items())


def _graph_url(path_or_url: str) -> str:
    url = path_or_url if path_or_url.startswith("https://") else f"{GRAPH}{path_or_url}"
    if not url.startswith(f"{GRAPH}/"):
        # Le token délégué ne doit jamais partir ailleurs que vers Graph.
        raise ValueError(f"URL hors Graph refusée : {url!r}")
    return url


async def _get(
    token: str, path_or_url: str, *, params: dict | None = None, prefer: str = ""
) -> Any:
    url = _graph_url(path_or_url)
    if params:
        url = f"{url}?{odata_query(params)}"
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    if prefer:
        headers["Prefer"] = prefer
    async with _client(timeout=httpx.Timeout(60.0)) as client:
        resp = await client.get(url, headers=headers)
    return _json_or_raise(resp)


async def _post(client: httpx.AsyncClient, token: str, path: str, body: dict) -> Any:
    """POST JSON vers Graph avec un client déjà ouvert (plusieurs appels d'affilée)."""
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    resp = await client.post(_graph_url(path), headers=headers, json=body)
    return _json_or_raise(resp)


def _json_or_raise(resp: httpx.Response) -> Any:
    if not resp.is_success:
        code = message = ""
        try:
            err = resp.json().get("error") or {}
            code, message = err.get("code", "") or "", err.get("message", "") or ""
        except ValueError:
            message = resp.text[:200]
        retry_after = resp.headers.get("Retry-After")
        raise GraphError(
            resp.status_code,
            code,
            message[:300],
            float(retry_after) if retry_after and retry_after.isdigit() else None,
        )
    return resp.json() if resp.content else {}


def _error(exc: GraphError, what: str) -> dict:
    if exc.status == 404:
        return not_found(what)
    if exc.status == 429:
        return throttled(retry_after=exc.retry_after)
    if exc.status in (401, 403):
        return {
            "error": "ACCESS_DENIED",
            "retryable": False,
            "message": (
                f"{what} : accès refusé par Microsoft 365 (HTTP {exc.status}, {exc.code}). "
                "Ne pas réessayer : l'expliquer à l'utilisateur."
            ),
        }
    return upstream_error(exc.status, f"{exc.code} {exc.message}".strip())


# ── Mise en forme ────────────────────────────────────────────────────────────


def clean_text(text: str) -> str:
    """Corps texte compact : fins de ligne unifiées, au plus une ligne vide de suite."""
    # Borne le travail des expressions ci-dessous (le corps est coupé à 6 000 ensuite).
    text = (text or "")[:100_000]
    text = text.replace("\r\n", "\n").replace("\r", "\n").replace("\u00a0", " ")
    text = _FIRST_CONTACT_RE.sub("", text, count=1)
    # Images de signature : « [cid:image001.png@01DB…] » n'apporte rien en texte.
    text = _CID_RE.sub("", text)
    text = _SAFELINK_RE.sub(lambda mt: f"<{urllib.parse.unquote(mt.group(1))}>", text)
    text = _DOUBLED_LINK_RE.sub(r"\1", text)
    text = "\n".join(line.rstrip() for line in text.split("\n"))
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def _address(recipient: dict) -> str:
    ea = (recipient or {}).get("emailAddress") or {}
    name, addr = (ea.get("name") or "").strip(), (ea.get("address") or "").strip()
    if name and addr and name.lower() != addr.lower():
        return f"{name} <{addr}>"
    return addr or name


def thread_message(m: dict, index: int) -> dict:
    sender = (m.get("from") or {}).get("emailAddress") or {}
    subject = m.get("subject") or ""
    full = clean_text((m.get("body") or {}).get("content", ""))
    unique = clean_text((m.get("uniqueBody") or {}).get("content", ""))
    # Un transfert garde tout son corps : le message transféré n'est souvent pas
    # dans le fil (ex. une alerte GitHub transférée au support).
    text = full if _FORWARD_RE.match(subject) or not unique else unique
    out: dict[str, Any] = {
        "index": index,
        "id": m.get("id", ""),
        "date": m.get("receivedDateTime", ""),
        "from_name": sender.get("name", ""),
        "from_email": sender.get("address", ""),
        "to": [a for a in (_address(r) for r in m.get("toRecipients") or []) if a],
    }
    if cc := [a for a in (_address(r) for r in m.get("ccRecipients") or []) if a]:
        out["cc"] = cc
    if m.get("hasAttachments"):
        out["has_attachments"] = True
    if len(text) > MESSAGE_MAX_CHARS:
        out["body_text"] = text[:MESSAGE_MAX_CHARS].rstrip() + " […]"
        out["body_truncated"] = True
    else:
        out["body_text"] = text
    return out


def _size(payload: dict) -> int:
    return len(json.dumps(payload, default=str, ensure_ascii=False))


def thread_page(messages: list[dict], offset: int, limit: int, base: dict) -> dict:
    """Page de messages à partir de ``offset`` : au plus ``limit`` messages et
    ``PAGE_MAX_CHARS`` sérialisés (toujours au moins un message)."""
    out: dict[str, Any] = {**base, "offset": offset, "messages": []}
    for i in range(offset, min(len(messages), offset + limit)):
        msg = thread_message(messages[i], i)
        out["messages"].append(msg)
        if len(out["messages"]) > 1 and _size(out) > PAGE_MAX_CHARS:
            out["messages"].pop()
            break
    end = offset + len(out["messages"])
    out["next_offset"] = end if end < len(messages) else None
    out["complete"] = out["next_offset"] is None
    if out["next_offset"] is not None:
        out["next_step"] = (
            f"Suite du fil : rappeler mail_get_thread avec le même conversation_id et "
            f"offset={end}. Lire toutes les pages avant de résumer."
        )
    return out


# ── mail_get_thread (remplace l'original) ────────────────────────────────────


class GetEmailThreadInput(BaseModel):
    conversation_id: str = Field(
        description=(
            "Le conversation_id renvoyé par mail_search / mail_list_recent (pas l'id du message ; "
            "un id de message est quand même accepté)."
        )
    )
    max_results: int = Field(20, description="Nombre maximum de messages par page (1-50).")
    offset: int = Field(
        0,
        ge=0,
        description="Position de lecture : 0, puis la valeur next_offset du résultat précédent.",
    )


async def _thread_messages(token: str, conversation_id: str) -> tuple[list[dict], bool]:
    params = {
        "$filter": f"{ANY_DATE} and conversationId eq '{escape_odata_string(conversation_id)}'",
        "$orderby": "receivedDateTime asc",
        "$select": _THREAD_SELECT,
        "$top": 50,
    }
    page = await _get(token, "/me/messages", params=params, prefer=PREFER_TEXT)
    items: list[dict] = list(page.get("value") or [])
    next_link = page.get("@odata.nextLink")
    while next_link and len(items) < MAX_THREAD_MESSAGES:
        page = await _get(token, next_link, prefer=PREFER_TEXT)
        items.extend(page.get("value") or [])
        next_link = page.get("@odata.nextLink")
    return items[:MAX_THREAD_MESSAGES], bool(next_link) or len(items) > MAX_THREAD_MESSAGES


@tool(
    description=(
        "Read every message of one email conversation, oldest first, given the conversation_id "
        "returned by mail_search / mail_list_recent / mail_list_flagged. Returns for each message "
        "its sender, recipients, date and plain-text body without the quoted earlier messages "
        "(forwards keep their full body), so it is the tool for understanding what was actually "
        "discussed before replying or summarising. Long threads come in pages: while next_offset "
        "is set, call again with the same conversation_id and offset=next_offset, and read every "
        "page before summarising. Requires Mail.Read."
    ),
    annotations=READ_ONLY,
    aliases=("get_email_thread",),
)
async def mail_get_thread(params: GetEmailThreadInput, context: dict) -> dict:
    token = context["access_token"]
    conversation_id = params.conversation_id.strip().strip("'\"").strip()
    if not conversation_id:
        return invalid_arguments(
            "conversation_id vide : le reprendre d'un résultat de mail_search."
        )
    try:
        try:
            messages, capped = await _thread_messages(token, conversation_id)
            refused: GraphError | None = None
        except GraphError as exc:
            # Un id de message dans le filtre conversationId : 400 ErrorInvalidValueForFilter.
            if exc.status != 400:
                raise
            messages, capped, refused = [], False, exc
        if not messages:
            # Le modèle passe souvent l'id du message à la place : on retrouve son fil.
            try:
                msg = await _get(
                    token,
                    f"/me/messages/{urllib.parse.quote(conversation_id, safe='')}",
                    params={"$select": "conversationId"},
                )
            except GraphError as exc:
                if exc.status not in (400, 404):
                    raise
                msg = {}
            if found := msg.get("conversationId"):
                conversation_id = found
                messages, capped = await _thread_messages(token, conversation_id)
            elif refused is not None:
                raise refused
    except GraphError as exc:
        return _error(exc, "conversation")
    if not messages:
        return not_found(
            "conversation (aucun message pour ce conversation_id : le reprendre tel quel "
            "du champ conversation_id d'un résultat de mail_search)"
        )
    if params.offset >= len(messages):
        return invalid_arguments(
            f"offset={params.offset} hors du fil ({len(messages)} messages) : repartir de 0."
        )
    base: dict[str, Any] = {
        "conversation_id": conversation_id,
        "subject": messages[0].get("subject", ""),
        "message_count": len(messages),
        "web_link": messages[-1].get("webLink", ""),
    }
    if capped:
        base["note"] = (
            f"Fil de plus de {MAX_THREAD_MESSAGES} messages : seuls les "
            f"{MAX_THREAD_MESSAGES} premiers sont lisibles ici."
        )
    return thread_page(messages, params.offset, max(1, min(params.max_results, 50)), base)


# ── mail_list_flagged (remplace l'original) ──────────────────────────────────


class GetFlaggedEmailsInput(BaseModel):
    max_results: int = Field(15, description="Maximum flagged emails to return")


@tool(
    description=(
        "List emails the signed-in user has flagged for follow-up, newest first. Returns id, "
        "subject, sender, date and preview. Flags are the user's own marker for 'come back to "
        "this', so use it for 'what do I still need to deal with' rather than mail_list_recent, "
        "which returns everything regardless of state. Requires Mail.Read."
    ),
    annotations=READ_ONLY,
    aliases=("get_flagged_emails",),
)
async def mail_list_flagged(params: GetFlaggedEmailsInput, context: dict) -> list[dict] | dict:
    token = context["access_token"]
    try:
        data = await _get(
            token,
            "/me/messages",
            params={
                "$filter": f"{ANY_DATE} and flag/flagStatus eq 'flagged'",
                "$orderby": "receivedDateTime desc",
                "$select": _SELECT,
                "$top": max(1, min(params.max_results, 50)),
            },
        )
    except GraphError as exc:
        return _error(exc, "flagged messages")
    return [_slim_msg(m) for m in (data.get("value") or [])]


# ── mail_search (remplace l'original) ────────────────────────────────────────

# Noms de dossiers connus de Graph (« well-known folder names ») : valables quelle
# que soit la langue de la boîte, passés tels quels dans /me/mailFolders/<nom>.
# L'original n'acceptait que inbox, sentitems, drafts, deleteditems et junkemail (+ all).
WELL_KNOWN_FOLDERS = frozenset(
    {
        "inbox",
        "sentitems",
        "drafts",
        "deleteditems",
        "junkemail",
        "archive",
        "outbox",
        "clutter",
        "conversationhistory",
        "scheduled",
        "recoverableitemsdeletions",
    }
)
# Dossiers lus par page lors de la résolution d'un chemin (Graph en renvoie 10 par défaut).
FOLDER_PAGE_SIZE = 100
# Garde-fou contre une suite de nextLink sans fin : 2 000 dossiers frères au plus.
MAX_FOLDER_PAGES = 20
# Noms cités dans l'erreur « dossier introuvable ».
MAX_LISTED_FOLDERS = 60


class SearchEmailsInput(BaseModel):
    # Mêmes noms, types et valeurs par défaut que l'original (contrat partagé
    # avec d'autres clients MCP) ; seules les descriptions changent.
    query: str = Field(description="Search keywords, subject, or sender name (KQL accepted)")
    max_results: int = Field(10, description="Maximum emails to return (1–50)")
    folder: str = Field(
        "inbox",
        description=(
            "Where to search: inbox | sentitems | drafts | archive | deleteditems | junkemail | all "
            "(whole mailbox except Deleted Items), a folder's display name, or a subfolder path "
            "'Parent/Child' from the mailbox root, e.g. 'Projects/Client A'."
        ),
    )


def _folder_key(name: str) -> str:
    """Clé de comparaison d'un nom de dossier : NFC, sans espaces de bord, sans casse."""
    return unicodedata.normalize("NFC", name or "").strip().casefold()


def _pick_folder(folders: list[dict], name: str) -> dict | None:
    """Le dossier de ce nom (casse ignorée ; à égalité, celui écrit exactement pareil)."""
    key = _folder_key(name)
    matches = [f for f in folders if _folder_key(f.get("displayName") or "") == key]
    exact = [f for f in matches if (f.get("displayName") or "").strip() == name.strip()]
    return (exact or matches or [None])[0]


def _folder_names(folders: list[dict]) -> list[str]:
    return sorted({(f.get("displayName") or "").strip() for f in folders} - {""}, key=str.casefold)


def _children_path(folder_id: str) -> str:
    return f"/me/mailFolders/{urllib.parse.quote(folder_id, safe='')}/childFolders"


async def _list_folders(token: str, path: str) -> list[dict]:
    """Tous les dossiers d'un niveau (``/me/mailFolders`` ou ``…/childFolders``), pages suivies."""
    page = await _get(token, path, params={"$select": "id,displayName", "$top": FOLDER_PAGE_SIZE})
    folders: list[dict] = list(page.get("value") or [])
    next_link, pages = page.get("@odata.nextLink"), 1
    while next_link and pages < MAX_FOLDER_PAGES:
        page = await _get(token, next_link)
        folders.extend(page.get("value") or [])
        next_link, pages = page.get("@odata.nextLink"), pages + 1
    return folders


def _listing(names: list[str]) -> str:
    shown = ", ".join(f"« {n} »" for n in names[:MAX_LISTED_FOLDERS]) or "aucun"
    if len(names) > MAX_LISTED_FOLDERS:
        shown += f" (+{len(names) - MAX_LISTED_FOLDERS} autres)"
    return shown


def _folder_not_found(
    folder: str,
    missing: str,
    parent: str,
    siblings: list[dict],
    top_level: list[dict],
    tool: str = "mail_search",
) -> dict:
    top_names = _folder_names(top_level)
    sub_names = _folder_names(siblings) if parent else []
    if parent:
        where = (
            f"« {parent} » n'a pas de sous-dossier « {missing} ». "
            f"Sous-dossiers de « {parent} » : {_listing(sub_names)}. "
        )
    else:
        where = f"aucun dossier « {missing} » à la racine de la boîte. "
    if tool == "mail_move":
        retry = (
            "Rappeler mail_move avec un de ces noms (sous-dossier : chemin « Parent/Enfant » depuis la "
            "racine) ou un nom connu (inbox, archive, junkemail). mail_move ne crée pas de dossier : "
            "s'il n'existe pas, le dire à l'utilisateur."
        )
    else:
        retry = (
            "Rappeler mail_search avec un de ces noms (sous-dossier : chemin « Parent/Enfant » "
            "depuis la racine), un nom connu (inbox, sentitems, drafts, archive, deleteditems, "
            "junkemail) ou all."
        )
    out: dict[str, Any] = {
        "error": "NOT_FOUND",
        "retryable": False,
        "message": f"Dossier « {folder} » introuvable : {where}Dossiers de premier niveau : {_listing(top_names)}. {retry}",
        "available_folders": top_names[:MAX_LISTED_FOLDERS],
    }
    if parent:
        out["available_subfolders"] = sub_names[:MAX_LISTED_FOLDERS]
    return out


async def find_folder(
    token: str, folder: str, tool: str = "mail_search"
) -> tuple[dict | None, dict | None]:
    """Le dossier demandé, ou une erreur prête à renvoyer (``tool`` choisit la consigne d'erreur).

    Dossier trouvé : ``{"id", "path", "chain", "well_known"}``. ``id`` est l'id Graph du
    dossier, ou le nom connu lui-même (accepté partout par Graph, ``well_known`` vrai) ;
    ``chain`` donne les ids du premier niveau jusqu'au dossier (sert à reconnaître un
    sous-dossier des Éléments supprimés).

    - nom connu → rendu tel quel, sans appel Graph ;
    - sinon chemin « Parent/Enfant » depuis la racine : chaque niveau est listé
      (``/me/mailFolders`` puis ``childFolders``, pages suivies) et comparé au
      displayName sans tenir compte de la casse. On liste au lieu de passer par
      ``$filter=displayName eq '…'`` : pas d'échappement à gérer (apostrophe, &, #,
      %, +), une comparaison insensible à la casse garantie, et la liste sert au
      message d'erreur. Le premier segment peut être un nom connu
      (« inbox/Clients ») ; un dossier de premier niveau dont le nom contient
      lui-même « / » est reconnu sous son nom complet.
    """
    raw = (folder or "").strip()
    key = _folder_key(raw)
    if key in WELL_KNOWN_FOLDERS:
        return {"id": key, "path": key, "chain": [key], "well_known": True}, None
    segments = [s.strip() for s in raw.split("/") if s.strip()]
    if not segments:
        if tool == "mail_move":
            return None, invalid_arguments(
                "destination vide : un nom connu (archive, inbox, junkemail…), un nom de dossier "
                "ou un chemin Parent/Enfant."
            )
        return None, invalid_arguments(
            "folder vide : inbox, sentitems, drafts, all, un nom de dossier ou un chemin Parent/Enfant."
        )
    top_level = await _list_folders(token, "/me/mailFolders")
    found = _pick_folder(top_level, raw) if len(segments) > 1 else None
    if found is not None:
        chain, names = [found["id"]], [(found.get("displayName") or raw).strip()]
    else:
        level: list[dict] = top_level
        chain, names = [], []
        for i, segment in enumerate(segments):
            found = _pick_folder(level, segment)
            if found is None and i == 0 and _folder_key(segment) in WELL_KNOWN_FOLDERS:
                found = {"id": _folder_key(segment), "displayName": segment}
            if found is None:
                return None, _folder_not_found(
                    raw, segment, "/".join(names), level, top_level, tool
                )
            chain.append(found["id"])
            names.append((found.get("displayName") or segment).strip())
            if i < len(segments) - 1:
                level = await _list_folders(token, _children_path(found["id"]))
    if found is None:  # inatteignable : chaque segment a trouvé son dossier
        return None, invalid_arguments(f"dossier « {raw} » non résolu.")
    return {"id": found["id"], "path": "/".join(names), "chain": chain, "well_known": False}, None


async def resolve_folder(token: str, folder: str) -> tuple[str, dict | None]:
    """Chemin Graph des messages du dossier demandé (mail_search), ou une erreur prête à renvoyer.

    - ``all`` → ``/me/messages``, comme l'original ;
    - nom connu → ``/me/mailFolders/<nom>/messages``, sans appel de plus (comme l'original) ;
    - sinon chemin « Parent/Enfant » résolu par ``find_folder``.
    """
    if _folder_key(folder) == "all":
        return "/me/messages", None
    found, error = await find_folder(token, folder)
    if error or found is None:
        return "", error or invalid_arguments(f"folder « {folder} » non résolu.")
    return f"/me/mailFolders/{urllib.parse.quote(found['id'], safe='')}/messages", None


@tool(
    description=(
        "Search the signed-in user's mailbox by keyword, subject or sender name; KQL works too "
        "(from:, subject:, received>=2026-12-01 AND received<2026-12-02). Returns id, subject, "
        "sender, date and a preview snippet, newest first, at most 50 per call. folder: a "
        "well-known name (inbox, sentitems, drafts, archive, deleteditems, junkemail, outbox), a "
        "folder's Outlook display name, or a subfolder path 'Parent/Child' from the mailbox root "
        "(e.g. 'Projects/Client A'; 'inbox/Client A' under the inbox), case-insensitive; "
        "subfolders are not searched. all = whole mailbox except Deleted Items. An unknown folder "
        "returns NOT_FOUND with the available folder names. Use mail_list_recent for the latest "
        "mail when no keyword or folder is involved, and mail_get_thread to read a whole "
        "conversation. Requires Mail.Read."
    ),
    annotations=READ_ONLY,
    aliases=("search_emails",),
)
async def mail_search(params: SearchEmailsInput, context: dict) -> list[dict] | dict:
    token = context["access_token"]
    what = f"dossier « {params.folder} »"
    try:
        path, error = await resolve_folder(token, params.folder)
        if error:
            return error
        # Même requête que l'original : un seul appel, une seule page (pas de nextLink).
        data = await _get(
            token,
            path,
            params={
                "$search": f'"{params.query}"',
                "$select": _SELECT,
                "$top": max(1, min(params.max_results, 50)),
            },
        )
    except GraphError as exc:
        return _error(exc, what)
    return [_slim_msg(m) for m in (data.get("value") or [])]


# ── mail_move (nouvel outil, écriture) ───────────────────────────────────────

# Messages déplacés par appel au plus (une boucle d'agent qui « range tout » passe par lots).
MAX_MOVE_MESSAGES = 20
# Intrabot coupe un appel MCP à 45 s : au-delà de ce budget, les messages restants ne sont
# pas tentés (rendus NOT_ATTEMPTED) plutôt que de perdre tout le résultat.
MOVE_BUDGET_SECONDS = 30.0
# Statuts qui touchent tout le lot (débit, jeton, droits) : on s'arrête au premier.
_STOP_BATCH_STATUSES = frozenset({401, 403, 429})
# Point d'injection des tests (budget de temps).
_now = time.monotonic


def _forbidden_destination(folder_id: str) -> bool:
    """Éléments supprimés ou Éléments récupérables (nom connu Graph) : jamais une destination."""
    key = _folder_key(folder_id)
    return key == "deleteditems" or key.startswith("recoverableitems")


def _refused(destination: str) -> dict:
    return {
        "error": "DESTINATION_REFUSED",
        "retryable": False,
        "message": (
            f"Destination « {destination} » refusée : c'est la corbeille (Éléments supprimés, "
            "ou un de ses sous-dossiers) ou les Éléments récupérables. mail_move déplace des "
            "messages, il ne supprime jamais. Choisir un autre dossier (archive par exemple) ; "
            "pour supprimer, l'utilisateur le fait lui-même dans Outlook."
        ),
    }


class MoveEmailsInput(BaseModel):
    message_ids: list[str] = Field(
        min_length=1,
        max_length=MAX_MOVE_MESSAGES,
        description=(
            f"Ids of the messages to move (1-{MAX_MOVE_MESSAGES}), exactly as returned in the id "
            "field of mail_search / mail_list_recent / mail_get_thread."
        ),
    )
    destination: str = Field(
        description=(
            "Destination folder: a well-known name (archive, inbox, junkemail, drafts, sentitems), "
            "a folder's display name, or a subfolder path 'Parent/Child' from the mailbox root, "
            "e.g. 'Notifications/Noise'. The folder must already exist. Deleted Items is refused."
        ),
    )

    @field_validator("message_ids", mode="before")
    @classmethod
    def _one_id_as_list(cls, value: Any) -> Any:
        # Un modèle passe souvent un seul id en chaîne : on l'accepte comme une liste d'un id.
        return [value] if isinstance(value, str) else value


def _clean_ids(raw_ids: list[str]) -> tuple[list[str], list[str], int]:
    """Ids nettoyés (espaces et guillemets de bord retirés), dans l'ordre et sans doublon,
    les ids refusés par la validation commune aux outils Graph, et le nombre de doublons."""
    ids: list[str] = []
    invalid: list[str] = []
    for raw in raw_ids:
        mid = (raw or "").strip().strip("'\"").strip()
        try:
            validate_graph_id(mid, "message_ids")
        except ValueError:
            invalid.append(raw)
            continue
        if len(mid) > 1024:
            invalid.append(raw[:60] + "…")
            continue
        ids.append(mid)
    unique = list(dict.fromkeys(ids))
    return unique, invalid, len(ids) - len(unique)


def _move_failure(exc: GraphError) -> dict:
    if exc.status == 404:
        return {
            "error": "NOT_FOUND",
            "retryable": False,
            "message": (
                "Message introuvable : id mal recopié, message supprimé ou déjà déplacé (un "
                "message déplacé change d'id). Reprendre l'id d'un nouveau mail_search."
            ),
        }
    err = _error(exc, "message")
    return {
        k: v
        for k, v in err.items()
        if k in ("error", "retryable", "message", "retry_after_seconds", "status_code")
    }


@tool(
    description=(
        "Move one or several emails (1-20 message ids from mail_search / mail_list_recent / "
        "mail_get_thread) to another Outlook folder of the signed-in user's mailbox. destination: "
        "a well-known name (archive, inbox, junkemail, …), a folder's display name, or a subfolder "
        "path 'Parent/Child' from the mailbox root (e.g. 'Notifications/Noise'), case-insensitive; "
        "the folder must already exist (an unknown one returns NOT_FOUND with the available "
        "folders). It only moves, it never deletes: Deleted Items and Recoverable Items are refused "
        "as destinations. Returns one result per message (ok, new_id, subject, or an error) and "
        "keeps going when one message fails. A moved message gets a NEW id: use new_id for any later "
        "action on it. Confirm with the user which messages go where before moving. "
        "Requires Mail.ReadWrite."
    ),
    annotations=WRITE_UPDATE,
)
async def mail_move(params: MoveEmailsInput, context: dict) -> dict:
    token = context["access_token"]
    destination = params.destination.strip()
    ids, invalid, duplicates = _clean_ids(params.message_ids)
    if invalid:
        return invalid_arguments(
            "Ids de message invalides : "
            + ", ".join(repr(i) for i in invalid[:5])
            + ". Les reprendre tels quels du champ id de mail_search / mail_list_recent.",
            invalid_ids=invalid[:MAX_MOVE_MESSAGES],
        )
    if _folder_key(destination) == "all":
        return invalid_arguments(
            "destination « all » : donner un dossier précis (archive, 'Parent/Enfant'…)."
        )
    if _forbidden_destination(destination):
        return _refused(destination)

    # Résolution du dossier : une seule fois pour tout le lot.
    try:
        folder, error = await find_folder(token, destination, tool="mail_move")
        if error or folder is None:
            return error or invalid_arguments(f"destination « {destination} » non résolue.")
        if any(_forbidden_destination(fid) for fid in folder["chain"]):
            return _refused(destination)
        if not folder["well_known"]:
            # Dossier trouvé par son nom (« Éléments supprimés », « Deleted Items »…) : on
            # compare aussi son id et ceux de ses parents à celui de la corbeille.
            deleted = await _get(token, "/me/mailFolders/deleteditems", params={"$select": "id"})
            if deleted.get("id") and deleted["id"] in folder["chain"]:
                return _refused(destination)
    except GraphError as exc:
        return _error(exc, f"dossier « {destination} »")

    results: list[dict] = []
    started = _now()
    stop: dict | None = None
    async with _client(timeout=httpx.Timeout(30.0)) as client:
        for mid in ids:
            if stop is None and results and _now() - started > MOVE_BUDGET_SECONDS:
                stop = {
                    "error": "NOT_ATTEMPTED",
                    "retryable": True,
                    "message": "Non tenté : temps imparti dépassé. Rappeler mail_move avec les ids restants.",
                }
            if stop is not None:
                results.append({"old_id": mid, "ok": False, **stop})
                continue
            try:
                moved = await _post(
                    client,
                    token,
                    f"/me/messages/{urllib.parse.quote(mid, safe='')}/move",
                    {"destinationId": folder["id"]},
                )
            except GraphError as exc:
                results.append({"old_id": mid, "ok": False, **_move_failure(exc)})
                if exc.status in _STOP_BATCH_STATUSES:
                    wait = f" après {exc.retry_after:g} s" if exc.retry_after else ""
                    stop = {
                        "error": "NOT_ATTEMPTED",
                        "retryable": exc.status == 429,
                        "message": (
                            f"Non tenté : Microsoft 365 a répondu HTTP {exc.status} au message "
                            f"précédent. Rappeler mail_move avec les ids restants{wait}."
                            if exc.status == 429
                            else f"Non tenté : accès refusé par Microsoft 365 (HTTP {exc.status})."
                        ),
                    }
                continue
            results.append(
                {
                    "old_id": mid,
                    "ok": True,
                    "new_id": (moved or {}).get("id", ""),
                    "subject": (moved or {}).get("subject", ""),
                }
            )

    moved_count = sum(1 for r in results if r["ok"])
    out: dict[str, Any] = {
        "destination": folder["path"],
        "moved": moved_count,
        "failed": len(results) - moved_count,
        "results": results,
    }
    if duplicates:
        out["duplicates_ignored"] = duplicates
    if moved_count:
        out["note"] = (
            "Un message déplacé change d'id : utiliser new_id pour toute action suivante "
            "(son conversation_id ne change pas)."
        )
    else:
        # Rien n'a bougé : signalé comme une erreur (isError) pour que le modèle ne l'annonce pas.
        out["error"] = "NOTHING_MOVED"
        out["retryable"] = any(r.get("retryable") for r in results)
        out["message"] = "Aucun message déplacé : voir l'erreur de chaque message dans results."
    return out
