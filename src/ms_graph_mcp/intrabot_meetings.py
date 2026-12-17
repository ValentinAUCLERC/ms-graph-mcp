"""Outils réunions Teams (transcriptions) remplacés par Intrabot.

Copié dans le package ``ms_graph_mcp`` au build de l'image (voir
``patch-meetings-tools.py``) et importé APRÈS les modules d'origine : les
``@tool`` de même nom remplacent ``meetings_list_with_transcripts`` et
``meetings_get_transcript`` dans le registre.

Pourquoi :
- l'amont retrouve la réunion par le filtre ``JoinWebUrl`` puis, en cas de 403,
  par ``/me/onlineMeetings/getAllTranscripts`` : cette fonction n'existe qu'en
  permission application (pas en délégué), donc le repli échoue toujours ;
- il renvoie le VTT brut (jusqu'à 100k caractères + 3k en double) : Intrabot
  coupe à 30k, le modèle résumait le premier tiers de la réunion ;
- une réunion récurrente garde la même URL : l'amont prenait la dernière
  transcription, pas celle de l'occurrence demandée ;
- les 403 n'expliquaient pas quoi faire (permission Entra manquante, accès
  Graph aux transcriptions coupé dans le Teams Admin Center…).

Ici :
- l'id de la réunion en ligne est calculé depuis l'URL Teams (fil + organisateur),
  ce qui marche pour l'organisateur ET les invités ; filtre JoinWebUrl en repli,
  seulement pour un vrai lien de réunion (« meetup-join » ou lien court « /meet/ ») :
  toute autre URL donne un 400 opaque de Graph ;
- un lien « récap » Teams (``/l/meetingrecap?…``) d'une réunion planifiée donne le
  même id ; celui d'un appel improvisé (chat de groupe, sans réunion ni événement)
  n'a pas de transcription lisible via Graph en délégué : l'outil le dit sans
  appeler Graph, renvoie drive_id/item_id pour l'outil natif ``stream_transcript``
  d'Intrabot et, à défaut, le lien de l'enregistrement pour que l'utilisateur
  télécharge la transcription depuis Stream ;
- la transcription est compactée en tours de parole « [mm:ss] Nom : texte »
  et paginée (``offset`` / ``next_offset``) sous la limite d'Intrabot ;
- si le tenant masque les intervenants, on relit au format sans attribution.

Toutes les requêtes Graph passent par ``_client`` pour être simulées dans les
tests (``tests/test_intrabot_meetings.py``).
"""

from __future__ import annotations

import asyncio
import base64
import html
import json
import re
import unicodedata
import urllib.parse
from dataclasses import dataclass
from datetime import UTC, date, datetime, timedelta
from typing import Any
from zoneinfo import ZoneInfo

import httpx
from pydantic import BaseModel, Field

from ms_graph_mcp.config import get_config
from ms_graph_mcp.errors import invalid_arguments, throttled, upstream_error
from ms_graph_mcp.tooling import READ_ONLY, tool

GRAPH = "https://graph.microsoft.com/v1.0"
LOCAL_TZ = ZoneInfo("Europe/Paris")
# Taille d'une page de transcription. Le résultat JSON (échappements + méta)
# doit rester sous la coupe à 30k caractères d'Intrabot.
CHUNK_CHARS = 22_000
# Un long monologue est recoupé pour garder un repère de temps régulier.
TURN_SPLIT_SECONDS = 120
TURN_MAX_CHARS = 1_500
# Frise de parole par intervenant (comme la vue « Intervenants » de Teams) :
# TIMELINE_BUCKETS cases, intensité 0-3 selon la part de la case où il parle.
TIMELINE_BUCKETS = 60
# Une transcription appartient à l'occurrence si elle démarre dans cette fenêtre.
MATCH_BEFORE = timedelta(minutes=30)
MATCH_AFTER_END = timedelta(hours=3)
VTT_ACCEPT = "text/vtt"
UNATTRIBUTED_ACCEPT = "application/vnd.microsoft.graph.transcript+text"
_EVENT_SELECT = "id,subject,start,end,organizer,attendees,isCancelled,isOnlineMeeting,onlineMeeting"


# ── HTTP ─────────────────────────────────────────────────────────────────────


def _client(**kwargs: Any) -> httpx.AsyncClient:
    """Point d'injection des tests (remplacé par un client MockTransport)."""
    return httpx.AsyncClient(verify=not get_config().disable_ssl_verify, **kwargs)


class GraphError(Exception):
    def __init__(
        self,
        status: int,
        code: str = "",
        inner: str = "",
        message: str = "",
        retry_after: float | None = None,
    ):
        super().__init__(f"HTTP {status} {code} {inner} {message}".strip())
        self.status = status
        self.code = code
        self.inner = inner
        self.message = message
        self.retry_after = retry_after


async def _get(
    token: str,
    path_or_url: str,
    *,
    params: dict | None = None,
    accept: str = "application/json",
    text: bool = False,
) -> Any:
    url = path_or_url if path_or_url.startswith("https://") else f"{GRAPH}{path_or_url}"
    if not url.startswith(f"{GRAPH}/"):
        # Le token délégué ne doit jamais partir ailleurs que vers Graph.
        raise ValueError(f"URL hors Graph refusée : {url!r}")
    headers = {"Authorization": f"Bearer {token}", "Accept": accept}
    async with _client(timeout=httpx.Timeout(60.0), follow_redirects=True) as client:
        resp = await client.get(url, params=params, headers=headers)
    if not resp.is_success:
        code = inner = message = ""
        try:
            err = resp.json().get("error") or {}
            code = err.get("code", "") or ""
            message = err.get("message", "") or ""
            inner = ((err.get("innerError") or err.get("innererror") or {}).get("code")) or ""
        except ValueError:
            message = resp.text[:200]
        retry_after = resp.headers.get("Retry-After")
        raise GraphError(
            resp.status_code,
            code,
            inner,
            message[:300],
            float(retry_after) if retry_after and retry_after.isdigit() else None,
        )
    if text:
        return resp.text
    return resp.json() if resp.content else {}


# ── Erreurs lisibles par le modèle ───────────────────────────────────────────

_NO_RETRY = " Ne pas réessayer : l'expliquer à l'utilisateur."


def _error(exc: GraphError, step: str) -> dict:
    """``step`` : "event", "meeting", "transcripts" ou "content"."""
    if exc.inner == "GraphAccessToTranscriptsDisabled":
        return {
            "error": "TRANSCRIPT_API_DISABLED",
            "retryable": False,
            "message": (
                "L'accès des applications aux transcriptions Teams est désactivé pour "
                "l'organisation. Un admin Teams doit l'activer : Teams Admin Center › Réunions › "
                "Paramètres de réunion › Accès API aux transcriptions › Microsoft Graph (et "
                "« Inclure l'attribution des intervenants »)." + _NO_RETRY
            ),
        }
    if exc.status == 429:
        return throttled(retry_after=exc.retry_after)
    if exc.status == 404:
        what = {
            "event": "Événement de calendrier introuvable (id mal recopié ?)",
            "meeting": "Réunion Teams introuvable ou expirée",
            "transcripts": "Réunion Teams introuvable ou expirée",
            "content": "Transcription introuvable (supprimée ou expirée)",
        }[step]
        return {"error": "NOT_FOUND", "retryable": False, "message": what + "." + _NO_RETRY}
    if exc.status in (401, 403):
        permission = {
            "event": "Calendars.Read",
            "meeting": "OnlineMeetings.Read",
            "transcripts": "OnlineMeetingTranscript.Read.All",
            "content": "OnlineMeetingTranscript.Read.All",
        }[step]
        return {
            "error": "ACCESS_DENIED",
            "retryable": False,
            "graph_error": f"HTTP {exc.status} {exc.code} {exc.inner} {exc.message}".strip(),
            "message": (
                f"Microsoft 365 refuse l'accès (HTTP {exc.status}). Causes possibles : la "
                f"permission déléguée {permission} n'est pas accordée à l'application Intrabot "
                "dans Entra (consentement administrateur), l'utilisateur n'était pas invité à "
                "cette réunion, ou sa connexion Microsoft 365 date d'avant l'ajout de la "
                "permission (la reconnecter dans Connexions)." + _NO_RETRY
            ),
        }
    return upstream_error(exc.status, f"{exc.code} {exc.message}".strip())


# ── Dates ────────────────────────────────────────────────────────────────────


def parse_graph_datetime(value: str, tz_name: str = "UTC") -> datetime | None:
    """« 2026-11-10T13:00:00.0000000 » (+ timeZone) ou ISO avec Z/offset → datetime UTC."""
    if not value:
        return None
    raw = value.strip()
    if raw.endswith("Z"):
        raw = raw[:-1] + "+00:00"
    # Graph renvoie 7 décimales, fromisoformat en accepte 6.
    raw = re.sub(r"(\.\d{6})\d+", r"\1", raw)
    try:
        dt = datetime.fromisoformat(raw)
    except ValueError:
        return None
    if dt.tzinfo is None:
        try:
            dt = dt.replace(tzinfo=UTC if tz_name in ("", "UTC") else ZoneInfo(tz_name))
        except Exception:  # noqa: BLE001 — fuseau Windows inconnu : on suppose UTC
            dt = dt.replace(tzinfo=UTC)
    return dt.astimezone(UTC)


def _event_dt(event: dict, key: str) -> datetime | None:
    node = event.get(key) or {}
    return parse_graph_datetime(node.get("dateTime", ""), node.get("timeZone", "UTC"))


def local_str(dt: datetime | None, fmt: str = "%Y-%m-%d %H:%M") -> str:
    return dt.astimezone(LOCAL_TZ).strftime(fmt) if dt else ""


def format_offset(seconds: float) -> str:
    total = int(seconds)
    h, rest = divmod(total, 3600)
    m, s = divmod(rest, 60)
    return f"{h}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


# ── Réunion en ligne depuis l'URL Teams ──────────────────────────────────────


def _split(url: str) -> urllib.parse.SplitResult | None:
    """URL découpée (schéma https supposé s'il manque), None si ce n'est pas du web."""
    url = url.strip()
    if url and "://" not in url:
        url = "https://" + url.lstrip("/")
    try:
        parsed = urllib.parse.urlsplit(url)
    except ValueError:
        return None
    return parsed if parsed.scheme in ("https", "http") else None


def _is_oid(value: str) -> bool:
    return bool(re.fullmatch(r"[0-9a-fA-F-]{36}", value or ""))


def _derived_meeting_id(oid: str, thread: str) -> str:
    return base64.b64encode(f"1*{oid}*0**{thread}".encode()).decode()


def parse_recap_url(url: str) -> dict[str, str] | None:
    """Paramètres décodés d'un lien « récap » Teams (``…/l/meetingrecap?threadId=…``).

    Teams le partage avec un enregistrement ou une transcription : il nomme le
    fil de conversation (``threadId``), l'organisateur (``organizerId``) et la
    vidéo (``driveId``, ``driveItemId``, ``fileUrl``), mais ce n'est pas un lien
    de réunion : le filtre JoinWebUrl de Graph le refuse (400 BadRequest 1026).
    ``None`` si l'URL n'est pas un lien de récap."""
    parsed = _split(url)
    if parsed is None or not parsed.path.rstrip("/").endswith("/l/meetingrecap"):
        return None
    query = urllib.parse.parse_qs(parsed.query)
    return {key: values[0].strip() for key, values in query.items() if values and values[0].strip()}


def _join_url_kind(url: str) -> str | None:
    """« meetup-join », « meet » (lien court), « recap » ou None (autre URL)."""
    parsed = _split(url)
    if parsed is None:
        return None
    if "/meetup-join/" in parsed.path:
        return "meetup-join"
    if parsed.path.startswith("/meet/"):
        return "meet"
    if parse_recap_url(url) is not None:
        return "recap"
    return None


def online_meeting_id_from_join_url(join_url: str) -> str | None:
    """Calcule l'id onlineMeeting depuis une URL « meetup-join » ou un lien de récap.

    Graph l'encode en base64 de ``1*{oid organisateur}*0**{id du fil}`` ; l'URL
    contient les deux. Les liens courts (``/meet/<id>?p=…``) n'ont pas ces
    informations : ``None`` (repli sur le filtre JoinWebUrl). Un récap n'en
    donne un que pour une réunion (fil ``19:meeting_…``) : un appel improvisé
    dans un chat n'a pas de réunion en ligne.
    """
    if (recap := parse_recap_url(join_url)) is not None:
        thread, oid = recap.get("threadId", ""), recap.get("organizerId", "")
        if not thread.startswith("19:meeting_") or "@thread" not in thread or not _is_oid(oid):
            return None
        return _derived_meeting_id(oid, thread)
    parsed = _split(join_url)
    if parsed is None or "/meetup-join/" not in parsed.path:
        return None
    thread = urllib.parse.unquote(parsed.path.split("/meetup-join/", 1)[1].split("/", 1)[0])
    if not thread.startswith("19:") or "@thread" not in thread:
        return None
    context = urllib.parse.parse_qs(parsed.query).get("context", [""])[0]
    try:
        oid = (json.loads(context) or {}).get("Oid", "")
    except ValueError:
        return None
    if not _is_oid(oid):
        return None
    return _derived_meeting_id(oid, thread)


def recap_without_meeting(recap: dict[str, str]) -> dict:
    """Récap Teams sans réunion en ligne retrouvable (appel improvisé…) : rien à
    demander à Graph. Oriente vers ``stream_transcript`` (drive_id + item_id de la
    vidéo), sinon vers la transcription téléchargée depuis Stream par l'utilisateur."""
    found: dict[str, str] = {}
    parsed = _split(recap.get("fileUrl", ""))
    if parsed is not None and parsed.hostname:
        # fileUrl décodé par parse_qs (« + » → espace) : chemin réencodé pour rester cliquable.
        name_path = urllib.parse.unquote(parsed.path)
        found["recording"] = name_path.rsplit("/", 1)[-1]
        # « ?web=1 » (mis par Teams) ouvre la vidéo dans le navigateur plutôt que de la télécharger.
        found["recording_url"] = urllib.parse.urlunsplit(
            (
                parsed.scheme,
                parsed.netloc,
                urllib.parse.quote(name_path, safe="/"),
                parsed.query,
                "",
            )
        )
    for key, field in (
        ("driveId", "drive_id"),
        ("driveItemId", "item_id"),
        ("threadId", "chat_id"),
    ):
        if recap.get(key):
            found[field] = recap[key]
    where = {
        "GroupChat": " dans une conversation de groupe",
        "OneOnOneChat": " dans une conversation à deux",
    }.get(recap.get("threadType", ""), "")
    adhoc = (
        bool(where)
        or recap.get("meetingType", "").lower() in ("", "unknown")
        or recap.get("iCalUid", "") in ("", "mis")
    )
    see = "l'enregistrement (recording_url)" if "recording_url" in found else "l'enregistrement"
    ask = (
        f"demande à l'utilisateur de télécharger la transcription (Stream : ouvrir {see} › "
        "Transcription › Télécharger, .docx ou .vtt) et de la joindre à la conversation."
    )
    if found.get("drive_id") and found.get("item_id"):
        # Outil natif d'Intrabot (PR parallèle) : lit la transcription Stream de la vidéo.
        action = (
            "Si l'outil stream_transcript est disponible, appelle-le avec "
            f"drive_id={found['drive_id']} et item_id={found['item_id']} ; la vidéo et ses "
            "vignettes : meetings_get_recording avec les mêmes drive_id et item_id. Sinon " + ask
        )
    else:
        action = ask[0].upper() + ask[1:]
    if adhoc:
        code = "ADHOC_CALL_TRANSCRIPT_UNAVAILABLE"
        message = (
            f"{action} Raison : ce lien est le récap d'un appel Teams improvisé{where} (pas de réunion "
            "planifiée ni d'événement de calendrier) ; Microsoft Graph ne donne pas sa transcription "
            "avec les droits délégués de cet outil. Ne pas réessayer cet outil ni chercher l'appel "
            "dans le calendrier."
        )
    else:
        code = "RECAP_WITHOUT_MEETING"
        message = (
            "Ce lien de récap Teams ne permet pas de retrouver la réunion (pas de fil « 19:meeting_… » "
            "avec son organisateur). Si c'est une réunion du calendrier, la retrouver avec "
            f"meetings_list_with_transcripts et passer son event_id. Sinon : {action}"
        )
    notes = []
    if "drive_id" in found:
        notes.append(
            "Les extraits de files_search ne sont que des bribes de la transcription : ne pas résumer "
            "à partir d'eux."
        )
    if "chat_id" in found:
        notes.append("chat_id : la conversation Teams liée (chat_list_messages).")
    out: dict[str, Any] = {"error": code, "retryable": False, "message": message, **found}
    if notes:
        out["note"] = " ".join(notes)
    return out


async def _meeting_id_by_filter(token: str, join_url: str) -> str | None:
    """Repli (liens courts, id calculé inconnu) : filtre JoinWebUrl.

    Seulement pour un vrai lien de réunion (« meetup-join » ou lien court
    « /meet/ ») : Graph répond 400 sans explication à toute autre URL (récap,
    SharePoint…) ; ``None`` sans appel dans ce cas.

    URL construite à la main : httpx écrit les espaces en « + », que l'OData de
    Graph ne lit pas comme des espaces. L'URL Teams déjà encodée (%3a…) passe
    telle quelle, puis réencodée (%253a) si Graph ne trouve rien : les deux
    usages sont rapportés selon les tenants."""
    if _join_url_kind(join_url) not in ("meetup-join", "meet"):
        return None
    value = join_url.replace("'", "''")
    for safe in ("%/:'?=,@()*!$;", "/:'?=,@()*!$;"):
        query = urllib.parse.quote(f"JoinWebUrl eq '{value}'", safe=safe)
        data = await _get(token, f"{GRAPH}/me/onlineMeetings?$filter={query}&$select=id")
        if items := data.get("value") or []:
            return items[0].get("id")
    return None


async def _list_transcripts(token: str, meeting_id: str) -> list[dict]:
    path = f"/me/onlineMeetings/{urllib.parse.quote(meeting_id, safe='')}/transcripts"
    data = await _get(token, path)
    items = list(data.get("value") or [])
    next_link = data.get("@odata.nextLink")
    while next_link and len(items) < 200:
        data = await _get(token, next_link)
        items.extend(data.get("value") or [])
        next_link = data.get("@odata.nextLink")
    items.sort(key=lambda t: t.get("createdDateTime") or "")
    return items


async def _meeting_and_transcripts(token: str, join_url: str) -> tuple[str | None, list[dict]]:
    """Id de la réunion en ligne + ses transcriptions. L'id calculé depuis l'URL
    évite le filtre JoinWebUrl ; s'il est refusé comme inconnu (404), repli sur le
    filtre. Lève GraphError pour les autres refus."""
    derived = online_meeting_id_from_join_url(join_url)
    if derived:
        try:
            return derived, await _list_transcripts(token, derived)
        except GraphError as exc:
            if exc.status != 404:
                raise
    meeting_id = await _meeting_id_by_filter(token, join_url)
    if not meeting_id:
        return None, []
    return meeting_id, await _list_transcripts(token, meeting_id)


def pick_transcripts(items: list[dict], start: datetime | None, end: datetime | None) -> list[dict]:
    """Transcriptions de l'occurrence [start, end] (une réunion récurrente garde la même
    URL, donc la même réunion en ligne). Sans horaire : la plus récente."""
    if start is None:
        return items[-1:] if items else []
    end = end or start + timedelta(hours=1)
    lo, hi = start - MATCH_BEFORE, end + MATCH_AFTER_END
    picked = []
    for t in items:
        created = parse_graph_datetime(t.get("createdDateTime", ""))
        if created and lo <= created <= hi:
            picked.append(t)
    return picked


# ── VTT → tours de parole ────────────────────────────────────────────────────


@dataclass
class Cue:
    start: float | None
    speaker: str
    text: str
    end: float | None = None


_TIME = r"(?:(\d+):)?(\d{1,2}):(\d{2})(?:[.,](\d{1,3}))?"
_TIMING_RE = re.compile(rf"^\s*{_TIME}\s+-->\s+(?:{_TIME})?")
_VOICE_RE = re.compile(r"<v(?:\.[^\s>]*)?\s+([^>]*)>(.*?)(?:</v>|$)", re.S)
_TAG_RE = re.compile(r"</?[^>]+>")


def _seconds(match: re.Match, first: int = 1) -> float | None:
    h, m, s, ms = (match.group(i) for i in range(first, first + 4))
    if m is None:
        return None
    return int(h or 0) * 3600 + int(m) * 60 + int(s) + int((ms or "0").ljust(3, "0")) / 1000


def _clean(text: str) -> str:
    return re.sub(r"\s+", " ", html.unescape(_TAG_RE.sub("", text))).strip()


def parse_vtt(content: str) -> list[Cue]:
    """WebVTT Teams (``<v Nom>texte</v>``), avec ou sans identifiants de cue.

    Sans aucune ligne de temps (format inconnu), chaque ligne non vide devient
    un segment sans horodatage plutôt que de tout perdre."""
    cues: list[Cue] = []
    blocks = re.split(r"\r?\n\s*\r?\n", content.replace("\ufeff", ""))
    for block in blocks:
        lines = [ln for ln in block.splitlines() if ln.strip()]
        timing = next(((i, m) for i, ln in enumerate(lines) if (m := _TIMING_RE.match(ln))), None)
        if timing is None:
            continue
        timing_idx, start, end = timing[0], _seconds(timing[1]), _seconds(timing[1], 5)
        payload = "\n".join(lines[timing_idx + 1 :])
        voices = _VOICE_RE.findall(payload)
        if voices:
            for speaker, text in voices:
                if cleaned := _clean(text):
                    cues.append(Cue(start, _clean(speaker), cleaned, end))
        elif cleaned := _clean(payload):
            cues.append(Cue(start, "", cleaned, end))
    if cues:
        return cues
    out = []
    for line in content.splitlines():
        line = line.strip()
        if line and line != "WEBVTT" and "-->" not in line:
            out.append(Cue(None, "", _clean(line)))
    return out


def compact_turns(cues: list[Cue]) -> list[str]:
    """Fusionne les cues consécutives d'un même intervenant en « [mm:ss] Nom : texte »."""
    turns: list[Cue] = []
    for cue in cues:
        cur = turns[-1] if turns else None
        if (
            cur is not None
            and cue.speaker == cur.speaker
            and len(cur.text) < TURN_MAX_CHARS
            and (
                cue.start is None or cur.start is None or cue.start - cur.start < TURN_SPLIT_SECONDS
            )
        ):
            cur.text = f"{cur.text} {cue.text}"
        else:
            turns.append(Cue(cue.start, cue.speaker, cue.text))
    lines = []
    for turn in turns:
        stamp = f"[{format_offset(turn.start)}] " if turn.start is not None else ""
        who = f"{turn.speaker} : " if turn.speaker else ""
        lines.append(f"{stamp}{who}{turn.text}")
    return lines


def speaker_shares(cues: list[Cue], buckets: int = TIMELINE_BUCKETS) -> list[dict]:
    """Part de parole (en caractères transcrits) et frise d'activité par intervenant.

    ``activity`` : ``buckets`` chiffres 0-3, un par tranche de la réunion
    (0 = muet, 1 = quelques mots, 3 = parle presque toute la tranche)."""
    totals: dict[str, int] = {}
    for cue in cues:
        if cue.speaker:
            totals[cue.speaker] = totals.get(cue.speaker, 0) + len(cue.text)
    whole = sum(totals.values()) or 1
    timed = [c for c in cues if c.speaker and c.start is not None]
    horizon = max(((c.end if c.end is not None else c.start) for c in timed), default=0.0) or 0.0
    width = max(horizon / buckets, 1.0)
    talk: dict[str, list[float]] = {name: [0.0] * buckets for name in totals}
    for c in timed:
        start = c.start or 0.0
        end = c.end if c.end is not None and c.end > start else start + 1.0
        i = int(start // width)
        while i < buckets and i * width < end:
            lo, hi = max(start, i * width), min(end, (i + 1) * width)
            talk[c.speaker][i] += max(hi - lo, 0.0)
            i += 1
    out = []
    for name, n in sorted(totals.items(), key=lambda kv: -kv[1]):
        row: dict[str, Any] = {"name": name, "share": f"{round(100 * n / whole)} %"}
        if timed:
            # Toute prise de parole se voit (≥ 1), même brève dans une longue tranche.
            row["activity"] = "".join(
                "0" if t < 0.5 else "1" if t / width < 0.35 else "2" if t / width < 0.7 else "3"
                for t in talk[name]
            )
        out.append(row)
    return out


def page(text: str, offset: int, size: int = CHUNK_CHARS) -> tuple[str, int | None]:
    """Coupe ``text`` à partir de ``offset`` sur une fin de ligne. Renvoie (morceau, suite)."""
    if offset >= len(text):
        return "", None
    end = offset + size
    if end >= len(text):
        return text[offset:], None
    cut = text.rfind("\n", offset, end)
    if cut <= offset:
        cut = end
    return text[offset:cut], cut + (1 if text[cut : cut + 1] == "\n" else 0)


# ── meetings_list_with_transcripts (remplace l'original) ────────────────────


class ListMeetingsInput(BaseModel):
    start_date: str = Field(
        "", description="Premier jour inclus, AAAA-MM-JJ (défaut : il y a 14 jours)."
    )
    end_date: str = Field("", description="Dernier jour inclus, AAAA-MM-JJ (défaut : aujourd'hui).")
    subject_contains: str = Field(
        "", description="Mots du titre de la réunion (sans accents ni casse), ex. 'youtrack'."
    )
    max_meetings: int = Field(15, ge=1, le=30, description="Nombre maximum de réunions (1-30).")


def _fold(text: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFKD", text.casefold()) if not unicodedata.combining(c)
    )


def _parse_day(value: str, default: date) -> date | None:
    if not value.strip():
        return default
    try:
        return date.fromisoformat(value.strip()[:10])
    except ValueError:
        return None


def _people(event: dict) -> tuple[str, list[str]]:
    organizer = ((event.get("organizer") or {}).get("emailAddress") or {}).get("name", "")
    attendees = [
        (a.get("emailAddress") or {}).get("name", "")
        or (a.get("emailAddress") or {}).get("address", "")
        for a in event.get("attendees") or []
    ]
    return organizer, [a for a in attendees if a]


@tool(
    description=(
        "List the signed-in user's Teams meetings (organised or attended) in a date range, most "
        "recent first, and tell for each whether a Teams transcript exists. Optional filter on "
        "words of the subject. Returns event_id, subject, local start/end (Europe/Paris), "
        "organiser, attendee count and transcript status. Use it to find the meeting to "
        "summarise, then call meetings_get_transcript with its event_id. "
        "Requires Calendars.Read, OnlineMeetings.Read and OnlineMeetingTranscript.Read.All."
    ),
    annotations=READ_ONLY,
    aliases=("get_meetings_with_transcripts",),
)
async def meetings_list_with_transcripts(params: ListMeetingsInput, context: dict) -> dict:
    token = context["access_token"]
    today = datetime.now(LOCAL_TZ).date()
    first = _parse_day(params.start_date, today - timedelta(days=14))
    last = _parse_day(params.end_date, today)
    if first is None or last is None:
        return invalid_arguments("Dates attendues au format AAAA-MM-JJ.")
    if last < first:
        first, last = last, first
    if (last - first).days > 92:
        return invalid_arguments("Fenêtre limitée à 92 jours : resserrer start_date/end_date.")
    window_start = datetime.combine(first, datetime.min.time(), LOCAL_TZ).astimezone(UTC)
    window_end = datetime.combine(
        last + timedelta(days=1), datetime.min.time(), LOCAL_TZ
    ).astimezone(UTC)
    try:
        data = await _get(
            token,
            "/me/calendarView",
            params={
                "startDateTime": window_start.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "endDateTime": window_end.strftime("%Y-%m-%dT%H:%M:%SZ"),
                "$select": _EVENT_SELECT,
                "$orderby": "start/dateTime desc",
                "$top": 200,
            },
        )
    except GraphError as exc:
        return _error(exc, "event")
    events = [
        e
        for e in data.get("value") or []
        if ((e.get("onlineMeeting") or {}).get("joinUrl")) and not e.get("isCancelled")
    ]
    if params.subject_contains.strip():
        words = _fold(params.subject_contains).split()
        events = [e for e in events if all(w in _fold(e.get("subject") or "") for w in words)]
    events = events[: params.max_meetings]
    now = datetime.now(UTC)
    past = [e for e in events if (_event_dt(e, "start") or now) < now]

    # Une réunion récurrente = une seule réunion en ligne : on ne relit ses
    # transcriptions qu'une fois. 5 requêtes Graph en parallèle au plus.
    by_url: dict[str, asyncio.Task] = {}
    gate = asyncio.Semaphore(5)

    async def transcripts_for(join_url: str) -> list[dict]:
        async with gate:
            return (await _meeting_and_transcripts(token, join_url))[1]

    for e in past:
        url = e["onlineMeeting"]["joinUrl"]
        if url not in by_url:
            by_url[url] = asyncio.ensure_future(transcripts_for(url))
    await asyncio.gather(*by_url.values(), return_exceptions=True)

    meetings, errors = [], []
    for e in events:
        start, end = _event_dt(e, "start"), _event_dt(e, "end")
        organizer, attendees = _people(e)
        row: dict[str, Any] = {
            "event_id": e.get("id", ""),
            "subject": e.get("subject", ""),
            "start": local_str(start),
            "end": local_str(end, "%H:%M"),
            "organizer": organizer,
            "attendees": len(attendees),
        }
        if start and start >= now:
            row["transcript"] = "à venir"
            meetings.append(row)
            continue
        task = by_url[e["onlineMeeting"]["joinUrl"]]
        exc = task.exception()
        if exc is None:
            count = len(pick_transcripts(task.result(), start, end))
            row["transcript"] = "disponible" if count else "aucune"
            if count > 1:
                row["transcript_parts"] = count
        else:
            err = (
                _error(exc, "transcripts")
                if isinstance(exc, GraphError)
                else upstream_error(0, f"{type(exc).__name__}: {exc}"[:200])
            )
            row["transcript"] = f"inconnu ({err['error']})"
            errors.append(err)
        meetings.append(row)

    out: dict[str, Any] = {
        "window": f"{first.isoformat()} → {last.isoformat()}",
        "returned": len(meetings),
        "meetings": meetings,
    }
    if errors and len(errors) == len(past):
        out["warning"] = errors[0]["message"]
        if graph_error := errors[0].get("graph_error"):
            out["graph_error"] = graph_error
    if not meetings:
        out["hint"] = (
            "Aucune réunion Teams dans cette fenêtre"
            + (" avec ces mots dans le titre" if params.subject_contains.strip() else "")
            + ". Élargir les dates ou retirer le filtre."
        )
    return out


# ── meetings_get_transcript (remplace l'original) ────────────────────────────


class GetTranscriptInput(BaseModel):
    event_id: str = Field(
        "", description="event_id renvoyé par meetings_list_with_transcripts (à privilégier)."
    )
    join_url: str = Field(
        "",
        description=(
            "Sinon : lien Teams de la réunion (https://teams.microsoft.com/l/meetup-join/… ou lien court "
            "…/meet/…) ou lien de récap d'un enregistrement (https://teams.microsoft.com/l/meetingrecap?…), "
            "collé tel quel."
        ),
    )
    offset: int = Field(
        0,
        ge=0,
        description="Position de lecture : 0, puis la valeur next_offset du résultat précédent.",
    )


@tool(
    description=(
        "Read the Teams transcript of one meeting as compact speaker turns "
        "'[mm:ss] Name : text' (elapsed time since the transcription started), with subject, "
        "local date, organiser and each speaker's share of the talk. Pass the event_id from "
        "meetings_list_with_transcripts (or a Teams join URL, or a Teams recap link "
        "'/l/meetingrecap?…' pasted by the user). Long meetings come in pages: "
        "while next_offset is set, call again with the same arguments and offset=next_offset, "
        "and read every page before summarising. "
        "Requires Calendars.Read, OnlineMeetings.Read and OnlineMeetingTranscript.Read.All."
    ),
    annotations=READ_ONLY,
    aliases=("get_meeting_transcript",),
)
async def meetings_get_transcript(params: GetTranscriptInput, context: dict) -> dict:
    token = context["access_token"]
    event_id, join_url = params.event_id.strip(), params.join_url.strip()
    if not event_id and not join_url:
        return invalid_arguments("Donner event_id (meetings_list_with_transcripts) ou join_url.")
    if join_url and not event_id:
        # Vérifié avant tout appel : Graph répond 400 sans explication à un lien qui
        # n'est pas un lien de réunion.
        kind = _join_url_kind(join_url)
        if kind is None:
            return invalid_arguments(
                "Lien non reconnu comme lien de réunion Teams. Attendu : "
                "https://teams.microsoft.com/l/meetup-join/…, un lien court …/meet/… ou un lien de récap "
                "…/l/meetingrecap?…. Sinon, retrouver la réunion avec meetings_list_with_transcripts et "
                "passer son event_id ; pour un lien SharePoint/OneDrive/Stream vers l'enregistrement, "
                "utiliser stream_transcript s'il est disponible, sinon files_resolve_url."
            )
        if kind == "recap" and online_meeting_id_from_join_url(join_url) is None:
            return recap_without_meeting(parse_recap_url(join_url) or {})

    meta: dict[str, Any] = {}
    start = end = None
    if event_id:
        try:
            event = await _get(
                token,
                f"/me/events/{urllib.parse.quote(event_id, safe='')}",
                params={"$select": _EVENT_SELECT},
            )
        except GraphError as exc:
            return _error(exc, "event")
        join_url = ((event.get("onlineMeeting") or {}).get("joinUrl")) or join_url
        start, end = _event_dt(event, "start"), _event_dt(event, "end")
        organizer, attendees = _people(event)
        meta = {
            "subject": event.get("subject", ""),
            "date": f"{local_str(start)}–{local_str(end, '%H:%M')}" if start else "",
            "organizer": organizer,
            "invited": attendees[:25],
        }
        if not join_url:
            return {
                **meta,
                "error": "NOT_A_TEAMS_MEETING",
                "retryable": False,
                "message": "Cet événement n'a pas de lien Teams : aucune transcription possible.",
            }

    try:
        meeting_id, items = await _meeting_and_transcripts(token, join_url)
    except GraphError as exc:
        return {**meta, **_error(exc, "transcripts")}
    if not meeting_id:
        return {
            **meta,
            "error": "NOT_FOUND",
            "retryable": False,
            "message": "Réunion Teams introuvable pour ce lien (lien incomplet ou réunion expirée).",
        }
    if not meta:
        # Lien seul : titre et horaire depuis la réunion en ligne (au mieux).
        try:
            om = await _get(
                token,
                f"/me/onlineMeetings/{urllib.parse.quote(meeting_id, safe='')}",
                params={"$select": "subject,startDateTime,endDateTime"},
            )
            meta = {
                "subject": om.get("subject") or "",
                "date": local_str(parse_graph_datetime(om.get("startDateTime", ""))),
            }
        except GraphError:
            pass
    picked = pick_transcripts(items, start, end)
    if not picked:
        other = [local_str(parse_graph_datetime(t.get("createdDateTime", ""))) for t in items]
        return {
            **meta,
            "error": "NO_TRANSCRIPT",
            "retryable": False,
            "message": (
                "Aucune transcription pour cette réunion : la transcription n'a pas été lancée "
                "pendant la réunion (bouton « Démarrer la transcription » dans Teams)."
            ),
            **({"other_occurrences_with_transcript": other[-10:]} if other else {}),
        }

    attributed = True
    lines: list[str] = []
    all_cues: list[Cue] = []
    base = f"/me/onlineMeetings/{urllib.parse.quote(meeting_id, safe='')}/transcripts"
    for idx, t in enumerate(picked):
        path = f"{base}/{urllib.parse.quote(t['id'], safe='')}/content"
        try:
            try:
                content = await _get(token, path, accept=VTT_ACCEPT, text=True)
            except GraphError as exc:
                if exc.inner != "SpeakerAttributionNotAllowed":
                    raise
                attributed = False
                content = await _get(token, path, accept=UNATTRIBUTED_ACCEPT, text=True)
        except GraphError as exc:
            return {**meta, **_error(exc, "content")}
        cues = parse_vtt(content)
        if idx:
            # Transcription relancée : repères comptés depuis le début de la première.
            t0 = parse_graph_datetime(picked[0].get("createdDateTime", ""))
            ti = parse_graph_datetime(t.get("createdDateTime", ""))
            shift = (ti - t0).total_seconds() if t0 and ti else 0.0
            for c in cues:
                c.start = None if c.start is None else c.start + shift
                c.end = None if c.end is None else c.end + shift
        all_cues.extend(cues)
        if len(picked) > 1:
            began = local_str(parse_graph_datetime(t.get("createdDateTime", "")), "%H:%M")
            lines.append(f"— Transcription {idx + 1}/{len(picked)} (démarrée à {began}) —")
        lines.extend(compact_turns(cues))

    full = "\n".join(lines)
    chunk, next_offset = page(full, params.offset)
    first_started = parse_graph_datetime(picked[0].get("createdDateTime", ""))
    last_start = max(
        ((c.end if c.end is not None else c.start) for c in all_cues if c.start is not None),
        default=None,
    )
    out: dict[str, Any] = {
        **meta,
        "transcription_started": local_str(first_started),
        "duration": format_offset(last_start) if last_start is not None else "",
        # La frise ne sert qu'une fois : seulement sur la première page.
        "speakers": [
            {k: v for k, v in sp.items() if k != "activity" or params.offset == 0}
            for sp in speaker_shares(all_cues)
        ],
        "total_chars": len(full),
        "offset": params.offset,
        "next_offset": next_offset,
        "complete": next_offset is None,
        "transcript": chunk,
    }
    if not attributed:
        out["note_speakers"] = (
            "Le tenant masque les noms des intervenants (réglage Teams « attribution des "
            "intervenants ») : ne pas deviner qui parle."
        )
    if next_offset is not None:
        out["next_step"] = (
            f"Suite : rappeler meetings_get_transcript avec les mêmes arguments et "
            f"offset={next_offset}. Ne pas résumer avant la dernière page."
        )
    if not full:
        out["note"] = "Transcription vide (réunion sans prise de parole transcrite)."
    return out
