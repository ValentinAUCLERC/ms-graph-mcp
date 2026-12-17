"""Vidéo d'une réunion Teams ou d'un fichier : miniature, vignettes aux repères, lien Stream.

Copié dans le package ``ms_graph_mcp`` au build (voir ``patch-meetings-tools.py``).

- Réunion (``event_id`` / ``join_url``) : le fichier vidéo est dans le OneDrive de
  l'organisateur (dossier Recordings), partagé en lecture avec les invités. On le
  retrouve par Microsoft Search (déjà couvert par les droits Fichiers du
  connecteur), au plus près de l'occurrence demandée.
- Fichier (``drive_id`` + ``item_id``, donnés par ``stream_transcript``, par l'erreur
  ADHOC_CALL_TRANSCRIPT_UNAVAILABLE ou par les outils de fichiers) : appel
  improvisé, vidéo déposée… Ni événement ni recherche, repères = temps de la vidéo.
- Miniature : l'API thumbnails de OneDrive (marche aussi pour les invités).
- Vignettes : images extraites aux repères demandés. Microsoft ne laisse
  télécharger l'enregistrement qu'à l'organisateur (et co-organisateurs) : pour
  les invités, pas de vignettes, le lien reste disponible.
- La vidéo (≈ 400 Mo/h) n'est jamais téléchargée en entier : PyAV lit le MP4
  par requêtes HTTP Range (``RangeReader``), quelques Mo par vignette.
- Réunion : les repères de la transcription comptent depuis le début de la
  transcription ; si l'API des enregistrements est autorisée
  (OnlineMeetingRecording.Read.All), on recale sur le début de l'enregistrement.

Les images partent en blocs MCP ``image`` (clé ``_images`` du résultat, voir le
patch de ``server.py``) : Intrabot les range en artefacts et donne au modèle des
références ``artifact:<id>``. Les vignettes portent ``audience: ["user",
"assistant"]`` (annotation MCP) : un client qui la lit les montre aussi au modèle ;
la miniature n'en a pas (affichée à l'utilisateur seulement).

Guide pas à pas illustré, en deux appels (``intrabot_captures`` fait le travail d'image) :
- ``preview`` : pour chaque repère, le texte lu sur l'écran partagé (tesseract) et un
  aperçu réduit annoté ``audience: ["assistant"]`` (pour le modèle seul) ; ni miniature
  ni image pour l'utilisateur ;
- ``frames`` : les images finales, interface Teams retirée (``trim``), textes demandés
  encadrés en rouge (``highlight``), recadrage facultatif (``crop``).
Les images décodées (et le texte lu) restent 10 min en mémoire : l'appel final ne relit
pas la vidéo, mais redemande toujours l'URL de téléchargement (même contrôle d'accès).
"""

from __future__ import annotations

import asyncio
import base64
import io
import json
import os
import re
import threading
import time
import unicodedata
import urllib.parse
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from typing import Any

import httpx
from pydantic import BaseModel, Field

from ms_graph_mcp import intrabot_meetings as mt
from ms_graph_mcp.errors import invalid_arguments
from ms_graph_mcp.tooling import READ_ONLY, tool

# 20 : un guide pas à pas illustré (15 à 20 étapes). La carte compte rendu en prend 8 au
# plus : consigne du skill, pas du code.
MAX_FRAMES = 20
# Résolution native d'un enregistrement Teams (1080p) : à 480 px, le texte d'un écran partagé
# est illisible, même agrandi (guide illustré, Word). ~100-150 Ko par vignette, extraction
# aussi rapide (le décodage coûte, pas la taille). thumbnail() ne grossit jamais l'image.
FRAME_WIDTH = 1920
FRAME_JPEG_QUALITY = 80
POSTER_SIZE = "c640x360"
# Bornes d'une extraction : au-delà, on rend ce qu'on a.
# Sous le délai d'un appel MCP côté Intrabot (45 s, apps/api/src/mcp/mcp-client.ts) : au-delà,
# tout l'appel est perdu, alors qu'en s'arrêtant ici on rend les vignettes déjà extraites.
FRAME_BUDGET_SECONDS = 30.0
FRAME_MAX_BYTES = 160 * 1024 * 1024
RANGE_BLOCK = 1024 * 1024
RANGE_CACHE_BLOCKS = 48
# Fenêtre où chercher le fichier : il est créé pendant ou juste après la réunion.
FILE_BEFORE = timedelta(minutes=30)
FILE_AFTER_END = timedelta(hours=6)
_DOWNLOAD_HOSTS = (".sharepoint.com",)
_THUMBNAIL_HOSTS = (".sharepoint.com", ".svc.ms")
# Annotation MCP des vignettes : vues aussi par le modèle (choisir et décrire les écrans
# d'un guide) quand le client la lit. La miniature n'en a pas (utilisateur seulement).
FRAME_AUDIENCE = ["user", "assistant"]
# Aperçus du mode preview : pour le modèle seul (Intrabot n'en fait pas d'artefact).
PREVIEW_AUDIENCE = ["assistant"]
PREVIEW_WIDTH = 960
PREVIEW_JPEG_QUALITY = 70
# Durée totale d'un appel (extraction + lecture du texte + rendu), sous les 45 s
# d'Intrabot : au-delà, on rend ce qui est prêt avec une note.
CALL_BUDGET_SECONDS = 35.0
# Temps gardé pour le rendu après l'extraction (lecture du texte, cadres, JPEG).
RENDER_RESERVE_SECONDS = 5.0
# En deçà, on ne lance plus tesseract (~0,9 s par image 1920×1080 sur un cœur).
OCR_MIN_SECONDS = 1.0
OCR_WORKERS = max(1, min(4, os.cpu_count() or 1))
MAX_HIGHLIGHTS = 5
MAX_HIGHLIGHT_CHARS = 120
# Cache des images décodées entre l'appel preview et l'appel final : JPEG presque sans
# perte (~0,3 Mo en 1080p), 10 min, 64 Mo au plus.
CACHE_JPEG_QUALITY = 92
FRAME_CACHE_TTL = 600.0
FRAME_CACHE_MAX_BYTES = 64 * 1024 * 1024
OCR_CACHE_MAX = 200


# ── Repères ──────────────────────────────────────────────────────────────────


def parse_stamp(value: str | int | float) -> float | None:
    """« 04:40 », « [1:02:03] », « 280 » → secondes."""
    if isinstance(value, (int, float)):
        return float(value) if value >= 0 else None
    raw = str(value).strip().strip("[]").strip()
    if re.fullmatch(r"\d+(\.\d+)?", raw):
        return float(raw)
    m = re.fullmatch(r"(?:(\d+):)?(\d{1,2}):(\d{2})", raw)
    if not m:
        return None
    h, mi, s = m.groups()
    return int(h or 0) * 3600 + int(mi) * 60 + int(s)


_STREAM_SITE = re.compile(r"^/(personal|sites|teams)/[^/]+/", re.IGNORECASE)


def stream_page(web_url: str) -> str:
    """Page Stream du fichier (``…/_layouts/15/stream.aspx?id=<chemin>``) : l'URL brute du
    fichier redirige vers ce lecteur en perdant ``nav`` (vidéo lue depuis le début)."""
    parts = urllib.parse.urlsplit(web_url)
    site = _STREAM_SITE.match(parts.path)
    if "/_layouts/" in parts.path.lower() or not site:
        return web_url
    path = urllib.parse.unquote(parts.path)
    return (
        f"{parts.scheme}://{parts.netloc}{site.group(0)}_layouts/15/stream.aspx"
        f"?id={urllib.parse.quote(path, safe='')}"
    )


def stream_link(web_url: str, seconds: float) -> str:
    """Lien qui ouvre l'enregistrement dans Stream à ``seconds`` (paramètre ``nav``, même
    contenu que « Copier le lien à l'heure actuelle » de Stream). Miroir : apps/web
    ``streamLink``."""
    nav = base64.b64encode(
        json.dumps(
            {
                "referralInfo": {
                    "referralApp": "StreamWebApp",
                    "referralView": "ShareDialog-Link",
                    "referralAppPlatform": "Web",
                    "referralMode": "view",
                },
                "playbackOptions": {"startTimeInSeconds": max(0, int(seconds))},
            },
            separators=(",", ":"),
        ).encode()
    ).decode()
    page = stream_page(web_url)
    sep = "&" if "?" in page else "?"
    return f"{page}{sep}nav={urllib.parse.quote(nav, safe='')}"


def _host_ok(url: str, suffixes: tuple[str, ...]) -> bool:
    try:
        parts = urllib.parse.urlsplit(url)
    except ValueError:
        return False
    host = (parts.hostname or "").lower()
    return parts.scheme == "https" and any(host.endswith(s) for s in suffixes)


# ── Lecture MP4 par plages HTTP ──────────────────────────────────────────────


def _sync_client(**kwargs: Any) -> httpx.Client:
    """Point d'injection des tests (client MockTransport)."""
    return httpx.Client(**kwargs)


class RangeReader(io.RawIOBase):
    """Fichier distant en lecture seule, lu par blocs avec ``Range`` (cache LRU).

    L'URL de téléchargement OneDrive est pré-authentifiée : aucun jeton n'est envoyé.
    """

    def __init__(self, url: str, *, block: int = RANGE_BLOCK, max_bytes: int = FRAME_MAX_BYTES):
        super().__init__()
        self._url = url
        self._block = block
        self._max_bytes = max_bytes
        self._pos = 0
        self._size: int | None = None
        self._cache: OrderedDict[int, bytes] = OrderedDict()
        self.downloaded = 0
        self._client = _sync_client(timeout=httpx.Timeout(30.0), follow_redirects=True)
        self._fetch(0)  # taille du fichier (Content-Range)

    def close(self) -> None:
        try:
            self._client.close()
        finally:
            super().close()

    def readable(self) -> bool:
        return True

    def seekable(self) -> bool:
        return True

    @property
    def size(self) -> int:
        return self._size or 0

    def tell(self) -> int:
        return self._pos

    def seek(self, offset: int, whence: int = io.SEEK_SET) -> int:
        if whence == io.SEEK_SET:
            self._pos = offset
        elif whence == io.SEEK_CUR:
            self._pos += offset
        elif whence == io.SEEK_END:
            self._pos = self.size + offset
        else:
            raise ValueError(whence)
        self._pos = max(0, self._pos)
        return self._pos

    def _fetch(self, index: int) -> bytes:
        if index in self._cache:
            self._cache.move_to_end(index)
            return self._cache[index]
        if self.downloaded >= self._max_bytes:
            raise OSError("Limite de téléchargement atteinte pour cet enregistrement.")
        start = index * self._block
        end = start + self._block - 1
        # En flux : si le serveur ignore Range (200), on ne lit pas les ~400 Mo de la vidéo.
        with self._client.stream(
            "GET", self._url, headers={"Range": f"bytes={start}-{end}"}
        ) as resp:
            if resp.status_code == 206:
                data = resp.read()
                total = resp.headers.get("Content-Range", "").rsplit("/", 1)[-1]
                if total.isdigit():
                    self._size = int(total)
            elif resp.status_code == 200:
                buf = bytearray()
                for chunk in resp.iter_bytes():
                    buf.extend(chunk)
                    if len(buf) > self._block:
                        break
                if start != 0 or len(buf) > self._block:
                    raise OSError("Le serveur de fichiers ignore les plages HTTP (Range).")
                data = bytes(buf)  # petit fichier servi en entier
                self._size = len(data)
            else:
                raise OSError(f"Téléchargement refusé (HTTP {resp.status_code}).")
        self.downloaded += len(data)
        self._cache[index] = data
        if len(self._cache) > RANGE_CACHE_BLOCKS:
            self._cache.popitem(last=False)
        return data

    def readinto(self, buffer) -> int:  # type: ignore[override]
        if self._size is not None and self._pos >= self._size:
            return 0
        view = memoryview(buffer).cast("B")
        done = 0
        while done < len(view):
            if self._size is not None and self._pos >= self._size:
                break
            index, within = divmod(self._pos, self._block)
            data = self._fetch(index)
            chunk = data[within : within + (len(view) - done)]
            if not chunk:
                break
            view[done : done + len(chunk)] = chunk
            done += len(chunk)
            self._pos += len(chunk)
        return done


def extract_frames(
    source: Any,
    targets: list[float],
    width: int = FRAME_WIDTH,
    *,
    quality: int = FRAME_JPEG_QUALITY,
    deadline: float | None = None,
) -> list[dict]:
    """Une image JPEG par repère (secondes depuis le début de la vidéo).

    ``source`` : chemin, URL ou objet fichier lisible et positionnable. Renvoie, dans
    l'ordre des repères : ``{"at", "time", "jpeg"}`` ou ``{"at", "error"}``. ``deadline``
    (horloge monotone) : par défaut FRAME_BUDGET_SECONDS à partir de maintenant."""
    import av  # import local : seul cet outil en a besoin
    from PIL import Image

    out: list[dict] = []
    if deadline is None:
        deadline = time.monotonic() + FRAME_BUDGET_SECONDS
    with av.open(source, mode="r") as container:
        stream = container.streams.video[0]
        stream.thread_type = "AUTO"
        duration = (
            float(stream.duration * stream.time_base)
            if stream.duration
            else (container.duration or 0) / 1_000_000
        )
        for target in targets:
            if time.monotonic() > deadline:
                out.append({"at": target, "error": "temps dépassé"})
                continue
            if duration and target > duration + 1:
                out.append({"at": target, "error": "au-delà de la fin de l'enregistrement"})
                continue
            try:
                container.seek(int(target / stream.time_base), stream=stream, backward=True)
                picked = None
                for decoded, frame in enumerate(container.decode(stream)):
                    picked = frame
                    if (frame.time is not None and frame.time >= target - 0.05) or decoded > 900:
                        break
                if picked is None:
                    out.append({"at": target, "error": "aucune image décodée"})
                    continue
                img = picked.to_image()
                img.thumbnail((width, width), Image.Resampling.LANCZOS)
                buf = io.BytesIO()
                img.convert("RGB").save(buf, "JPEG", quality=quality, optimize=True)
                out.append({"at": target, "time": picked.time, "jpeg": buf.getvalue()})
            except Exception as exc:  # noqa: BLE001 — une vignette ratée n'arrête pas les autres
                out.append({"at": target, "error": f"{type(exc).__name__}: {exc}"[:160]})
    return out


def _frames_from_url(url: str, targets: list[float], **kwargs: Any) -> tuple[list[dict], int]:
    reader = RangeReader(url)
    try:
        return extract_frames(reader, targets, **kwargs), reader.downloaded
    finally:
        reader.close()


class _TtlCache:
    """Cache mémoire borné (durée de vie, octets ou nombre d'entrées), sûr entre fils."""

    def __init__(self, ttl: float, max_bytes: int = 0, max_items: int = 0):
        self.ttl, self.max_bytes, self.max_items = ttl, max_bytes, max_items
        self._items: OrderedDict[Any, tuple[float, int, Any]] = OrderedDict()
        self._bytes = 0
        self._lock = threading.Lock()

    def get(self, key: Any) -> Any:
        with self._lock:
            hit = self._items.get(key)
            if hit is None:
                return None
            if hit[0] < time.monotonic():
                self._drop(key)
                return None
            self._items.move_to_end(key)
            return hit[2]

    def put(self, key: Any, value: Any, size: int = 1) -> None:
        with self._lock:
            if key in self._items:
                self._drop(key)
            self._items[key] = (time.monotonic() + self.ttl, size, value)
            self._bytes += size
            while self._items and (
                (self.max_bytes and self._bytes > self.max_bytes)
                or (self.max_items and len(self._items) > self.max_items)
            ):
                self._drop(next(iter(self._items)))

    def clear(self) -> None:
        with self._lock:
            self._items.clear()
            self._bytes = 0

    def _drop(self, key: Any) -> None:
        _, size, _ = self._items.pop(key)
        self._bytes -= size


# Clé : (chemin Graph du fichier, taille du fichier, repère en secondes). Une image n'est
# reprise qu'après un nouveau GET …/content réussi : même contrôle d'accès qu'une lecture.
_FRAME_CACHE = _TtlCache(FRAME_CACHE_TTL, max_bytes=FRAME_CACHE_MAX_BYTES)
_OCR_CACHE = _TtlCache(FRAME_CACHE_TTL, max_items=OCR_CACHE_MAX)


def _grab_frames(
    video_key: tuple[str, int],
    url: str,
    targets: list[float],
    deadline: float,
) -> tuple[list[dict], int, int, str]:
    """Images des repères (JPEG CACHE_JPEG_QUALITY, taille native) : cache, sinon vidéo.

    Renvoie (images dans l'ordre des repères, octets lus, images reprises du cache,
    erreur de lecture de la vidéo ou "")."""
    keys = [(*video_key, round(t, 2)) for t in targets]
    found: dict[Any, dict] = {}
    for key in keys:
        hit = _FRAME_CACHE.get(key)
        if hit is not None:
            found[key] = hit
    hits = len(found)
    missing = list(dict.fromkeys(k for k in keys if k not in found))
    downloaded, error = 0, ""
    if missing:
        try:
            frames, downloaded = _frames_from_url(
                url,
                [k[-1] for k in missing],
                quality=CACHE_JPEG_QUALITY,
                deadline=deadline,
            )
        except Exception as exc:  # noqa: BLE001 — les images du cache restent utilisables
            frames, error = [], f"{type(exc).__name__}: {exc}"
        for key, frame in zip(missing, frames):
            found[key] = frame
            if frame.get("jpeg"):
                _FRAME_CACHE.put(key, frame, len(frame["jpeg"]))
    out = [
        found.get(k) or {"at": k[-1], "error": error[:160] or "image non extraite"} for k in keys
    ]
    return out, downloaded, hits, error


# ── Recherche du fichier ─────────────────────────────────────────────────────


async def _post(token: str, path: str, body: dict) -> dict:
    headers = {"Authorization": f"Bearer {token}", "Accept": "application/json"}
    async with mt._client(timeout=httpx.Timeout(60.0)) as client:
        resp = await client.post(f"{mt.GRAPH}{path}", json=body, headers=headers)
    if not resp.is_success:
        err = {}
        try:
            err = resp.json().get("error") or {}
        except ValueError:
            pass
        raise mt.GraphError(
            resp.status_code, err.get("code", ""), "", (err.get("message") or "")[:300]
        )
    return resp.json() if resp.content else {}


def _words(text: str) -> list[str]:
    folded = "".join(
        c for c in unicodedata.normalize("NFKD", text.casefold()) if not unicodedata.combining(c)
    )
    return [w for w in re.split(r"[^a-z0-9]+", folded) if len(w) > 1]


async def _search_recordings(token: str, subject: str) -> list[dict]:
    words = _words(subject)[:8]
    query = " ".join(words + ["filetype:mp4"])
    body = {
        "requests": [
            {"entityTypes": ["driveItem"], "query": {"queryString": query}, "from": 0, "size": 25}
        ]
    }
    data = await _post(token, "/search/query", body)
    items: list[dict] = []
    for response in data.get("value") or []:
        for container in response.get("hitsContainers") or []:
            for hit in container.get("hits") or []:
                res = hit.get("resource") or {}
                if (res.get("name") or "").lower().endswith(".mp4"):
                    items.append(res)
    return items


def pick_recording_file(
    items: list[dict],
    subject: str,
    start: datetime | None,
    end: datetime | None,
    recorded_at: datetime | None = None,
) -> dict | None:
    """Le fichier de l'occurrence : nom proche du titre, créé dans la fenêtre de la
    réunion, le plus près du début de l'enregistrement (ou de la réunion)."""
    wanted = set(_words(subject))
    anchor = recorded_at or start
    best, best_key = None, None
    for it in items:
        created = mt.parse_graph_datetime(it.get("createdDateTime", ""))
        if (
            start
            and created
            and not (start - FILE_BEFORE <= created <= (end or start) + FILE_AFTER_END)
        ):
            continue
        name_words = set(_words(it.get("name", "")))
        overlap = len(wanted & name_words) / (len(wanted) or 1)
        if wanted and overlap < 0.5:
            continue
        gap = abs((created - anchor).total_seconds()) if created and anchor else 0.0
        key = (-overlap, gap)
        if best_key is None or key < best_key:
            best, best_key = it, key
    return best


async def _recording_started(
    token: str, meeting_id: str, start: datetime | None, end: datetime | None
) -> datetime | None:
    """Début de l'enregistrement (API des enregistrements) ; None sans le droit."""
    try:
        data = await mt._get(
            token, f"/me/onlineMeetings/{urllib.parse.quote(meeting_id, safe='')}/recordings"
        )
    except mt.GraphError:
        return None
    items = sorted(data.get("value") or [], key=lambda r: r.get("createdDateTime") or "")
    picked = mt.pick_transcripts(items, start, end)
    return mt.parse_graph_datetime(picked[0].get("createdDateTime", "")) if picked else None


async def _download_url(token: str, base: str) -> tuple[str, int | None]:
    """URL pré-signée du fichier : ``GET …/content`` répond 302 vers elle (documenté), sans
    suivre la redirection ni lire le corps. Renvoie (url, statut HTTP si échec)."""
    headers = {"Authorization": f"Bearer {token}"}
    async with mt._client(timeout=httpx.Timeout(30.0), follow_redirects=False) as client:
        async with client.stream("GET", f"{mt.GRAPH}{base}/content", headers=headers) as resp:
            if resp.status_code in (301, 302, 303, 307, 308):
                location = resp.headers.get("location", "")
                return (
                    (location, None)
                    if _host_ok(location, _DOWNLOAD_HOSTS)
                    else ("", resp.status_code)
                )
            return "", resp.status_code


async def _fetch_thumbnail(url: str) -> bytes | None:
    if not _host_ok(url, _THUMBNAIL_HOSTS):
        return None
    async with mt._client(timeout=httpx.Timeout(30.0), follow_redirects=True) as client:
        resp = await client.get(url)
    if not resp.is_success or not resp.headers.get("content-type", "").startswith("image/"):
        return None
    return resp.content


# ── Outil ────────────────────────────────────────────────────────────────────


class FrameRequest(BaseModel):
    at: str = Field(..., description="Repère de l'étape (mm:ss ou h:mm:ss), comme dans at.")
    highlight: list[str] = Field(
        default_factory=list,
        description=(
            "Textes EXACTS à encadrer en rouge (bouton, menu, onglet, champ sur lequel agir), "
            "recopiés du texte lu (ocr) par preview ; numérotés 1, 2… s'il y en a plusieurs. "
            f"Au plus {MAX_HIGHLIGHTS}. Vide = image sans cadre."
        ),
    )
    crop: list[int] = Field(
        default_factory=list,
        description=(
            "Facultatif : zone à garder [x0, y0, x1, y1] en millièmes de l'image détourée (celle "
            "de l'aperçu), ex. [0, 0, 500, 500] = quart haut gauche. Vide = image entière."
        ),
    )


class GetRecordingInput(BaseModel):
    event_id: str = Field(
        "",
        description="event_id renvoyé par meetings_list_with_transcripts (à privilégier pour une réunion du calendrier).",
    )
    join_url: str = Field("", description="Sinon : lien Teams de la réunion.")
    drive_id: str = Field(
        "",
        description=(
            "Avec item_id : la vidéo elle-même, sans recherche (appel Teams improvisé, vidéo déposée "
            "dans OneDrive ou SharePoint). Valeurs données par stream_transcript, par l'erreur "
            "ADHOC_CALL_TRANSCRIPT_UNAVAILABLE de meetings_get_transcript ou par les outils de "
            "fichiers. Prioritaire sur event_id et join_url."
        ),
    )
    item_id: str = Field(
        "", description="Avec drive_id : identifiant du fichier vidéo (ex. 01ABC…)."
    )
    at: list[str] = Field(
        default_factory=list,
        description=(
            "Repères où prendre une vignette, ex. ['04:40', '1:02:03'] "
            f"(au plus {MAX_FRAMES}) : ceux des notes de la transcription (carte compte rendu). "
            "Avec drive_id + item_id : temps de la vidéo (repères de stream_transcript). Vide = "
            "miniature et lien seulement. Guide pas à pas : preview puis frames."
        ),
    )
    preview: bool = Field(
        False,
        description=(
            "Repérage d'un guide pas à pas : pour chaque repère (at ou frames[].at), le texte lu "
            "sur l'écran partagé (ocr) et un aperçu réduit que toi seul vois. Ni miniature ni image "
            "pour l'utilisateur : rappeler ensuite l'outil avec frames pour les images finales."
        ),
    )
    frames: list[FrameRequest] = Field(
        default_factory=list,
        description=(
            f"Images finales d'un guide pas à pas (au plus {MAX_FRAMES}), une par étape : repère, "
            "textes à encadrer en rouge, recadrage. Interface Teams retirée par défaut. Sans "
            "miniature. À citer par leur référence artifact:<id>."
        ),
    )
    trim: bool | None = Field(
        None,
        description=(
            "Retirer l'interface Teams (colonne des participants, bandeau du bas, bandes noires) "
            "pour ne garder que l'écran partagé. Par défaut : oui avec preview et frames, non avec "
            "at seul. Sans effet si l'écran partagé n'est pas reconnu avec certitude (image entière)."
        ),
    )

    @classmethod
    def model_json_schema(cls, *args: Any, **kwargs: Any) -> dict[str, Any]:
        # frames est une liste d'objets : schéma recopié sur place, sans $defs/$ref, que
        # tous les fournisseurs de modèles ne résolvent pas.
        return _inline_refs(super().model_json_schema(*args, **kwargs))


def _inline_refs(schema: dict[str, Any]) -> dict[str, Any]:
    """Remplace chaque ``{"$ref": "#/$defs/X"}`` par la définition X (sans ``title``)."""
    schema = dict(schema)
    defs = schema.pop("$defs", {})

    def walk(node: Any) -> Any:
        if isinstance(node, dict):
            ref = node.get("$ref", "")
            if isinstance(ref, str) and ref.startswith("#/$defs/"):
                rest = {k: v for k, v in node.items() if k != "$ref"}
                return walk({**defs[ref.rsplit("/", 1)[-1]], **rest})
            # « title » texte = titre généré par pydantic ; une propriété nommée title est un objet.
            return {
                k: walk(v) for k, v in node.items() if not (k == "title" and isinstance(v, str))
            }
        if isinstance(node, list):
            return [walk(v) for v in node]
        return node

    return walk(schema)


@dataclass
class _Video:
    """Fichier vidéo retrouvé, et comment y caler les repères."""

    subject: str
    base: str  # /drives/{drive}/items/{item}, identifiants encodés
    item: dict
    web_url: str
    shift: float = 0.0
    notes: list[str] = field(default_factory=list)


def _item_path(drive_id: str, item_id: str) -> str:
    return f"/drives/{urllib.parse.quote(drive_id, safe='')}/items/{urllib.parse.quote(item_id, safe='')}"


async def _meeting_video(
    token: str, event_id: str, join_url: str, with_stamps: bool
) -> _Video | dict:
    """Réunion (event_id / join_url) : titre et créneau, puis recherche du MP4 de l'occurrence."""
    subject, start, end = "", None, None
    if event_id:
        try:
            event = await mt._get(
                token,
                f"/me/events/{urllib.parse.quote(event_id, safe='')}",
                params={"$select": "subject,start,end,onlineMeeting"},
            )
        except mt.GraphError as exc:
            return mt._error(exc, "event")
        subject = event.get("subject") or ""
        start, end = mt._event_dt(event, "start"), mt._event_dt(event, "end")
        join_url = ((event.get("onlineMeeting") or {}).get("joinUrl")) or join_url

    meeting_id = mt.online_meeting_id_from_join_url(join_url) if join_url else None
    transcript_started = recorded_at = None
    if meeting_id:
        try:
            transcripts = mt.pick_transcripts(
                await mt._list_transcripts(token, meeting_id), start, end
            )
            if transcripts:
                transcript_started = mt.parse_graph_datetime(
                    transcripts[0].get("createdDateTime", "")
                )
        except mt.GraphError:
            pass
        recorded_at = await _recording_started(token, meeting_id, start, end)
        if not subject:
            try:
                om = await mt._get(
                    token,
                    f"/me/onlineMeetings/{urllib.parse.quote(meeting_id, safe='')}",
                    params={"$select": "subject,startDateTime,endDateTime"},
                )
                subject = om.get("subject") or ""
                start = start or mt.parse_graph_datetime(om.get("startDateTime", ""))
            except mt.GraphError:
                pass
    if not subject:
        return invalid_arguments("Titre de la réunion introuvable : passer par event_id.")

    try:
        found = pick_recording_file(
            await _search_recordings(token, subject), subject, start, end, recorded_at
        )
    except mt.GraphError as exc:
        return mt._error(exc, "event")
    if not found:
        return {
            "subject": subject,
            "error": "NO_RECORDING",
            "retryable": False,
            "message": (
                "Aucun enregistrement trouvé pour cette réunion : elle n'a pas été enregistrée "
                "(transcription seule), ou l'enregistrement a expiré ou n'est pas partagé avec "
                "l'utilisateur. Faire la carte sans vidéo."
            ),
        }

    base = _item_path((found.get("parentReference") or {}).get("driveId", ""), found.get("id", ""))
    try:
        item = await mt._get(
            token,
            base,
            params={"$select": "id,name,webUrl,size,video,createdDateTime"},
        )
    except mt.GraphError as exc:
        return {"subject": subject, **mt._error(exc, "content")}

    shift = 0.0
    notes: list[str] = []
    if transcript_started and recorded_at:
        shift = (transcript_started - recorded_at).total_seconds()
    elif with_stamps:
        notes.append(
            "Début de l'enregistrement inconnu (droit OnlineMeetingRecording.Read.All absent) : "
            "repères supposés alignés sur la transcription."
        )
    return _Video(
        subject, base, item, item.get("webUrl") or found.get("webUrl") or "", shift, notes
    )


def _file_error(exc: mt.GraphError) -> dict:
    if exc.status == 404:
        return {
            "error": "NOT_FOUND",
            "retryable": False,
            "message": (
                "Fichier introuvable : drive_id/item_id mal recopiés, ou vidéo supprimée. Reprendre "
                "les valeurs exactes données par stream_transcript ou les outils de fichiers."
            ),
        }
    if exc.status in (401, 403):
        return {
            "error": "ACCESS_DENIED",
            "retryable": False,
            "graph_error": f"HTTP {exc.status} {exc.code} {exc.inner} {exc.message}".strip(),
            "message": (
                f"Microsoft 365 refuse l'accès à cette vidéo (HTTP {exc.status}) : elle n'est pas "
                "partagée avec l'utilisateur. Ne pas réessayer."
            ),
        }
    return mt._error(exc, "content")  # 429 (throttled) et autres statuts


async def _file_video(token: str, drive_id: str, item_id: str) -> _Video | dict:
    """drive_id + item_id : la vidéo elle-même (appel improvisé, vidéo déposée…), ni
    événement ni recherche."""
    base = _item_path(drive_id, item_id)
    try:
        item = await mt._get(
            token,
            base,
            params={"$select": "id,name,webUrl,size,video,file,folder,createdDateTime"},
        )
    except mt.GraphError as exc:
        return _file_error(exc)
    name = item.get("name") or ""
    mime = ((item.get("file") or {}).get("mimeType") or "").lower()
    if not (item.get("video") or mime.startswith("video/")):
        kind = "un dossier" if item.get("folder") else f"type {mime or 'inconnu'}"
        return {
            "error": "NOT_A_VIDEO",
            "retryable": False,
            "name": name,
            "message": (
                f"« {name} » n'est pas une vidéo ({kind}) : meetings_get_recording ne lit que des "
                "vidéos (MP4…). Vérifier que drive_id/item_id sont ceux de la vidéo."
            ),
        }
    subject = name.rsplit(".", 1)[0] if "." in name.lstrip(".") else name
    # Décalage nul : les repères de stream_transcript (ou choisis dans la vidéo) comptent depuis
    # le début du fichier lui-même, pas depuis une transcription Teams démarrée à part.
    return _Video(subject, base, item, item.get("webUrl") or "", 0.0, [])


@dataclass
class _Shot:
    """Un repère demandé : simple vignette, ou étape d'un guide (textes à encadrer, recadrage)."""

    label: str
    sec: float
    highlight: list[str] = field(default_factory=list)
    crop: tuple[int, int, int, int] | None = None


HOW_TO_USE_AT = (
    "Les images sont listées sous ce résultat dans l'ordre de `images` (1 = première), "
    "chacune avec sa référence artifact:<id> ; frames[].image = rang de la vignette du "
    "repère, frames[].link ouvre la vidéo à ce moment. Carte compte rendu : la miniature "
    "va dans video.miniature, chaque vignette dans `image` de la note du même repère ; "
    "video.url = recording.web_url, video.decalage = offset_seconds. Guide pas à pas : "
    "rappeler plutôt l'outil avec preview: true, puis frames (images détourées, élément à "
    "cliquer encadré). Les vignettes te sont aussi montrées si le client le permet : ne "
    "décris jamais un écran que tu ne vois pas."
)
HOW_TO_USE_PREVIEW = (
    "Aperçus pour toi seul : l'utilisateur ne les voit pas, ne les cite pas (aucune référence "
    "artifact). frames[].ocr = texte lu sur l'écran partagé, dans l'ordre de lecture ; "
    "frames[].image = rang de l'aperçu ; detoure = interface Teams retirée. Pour le guide : "
    "garde un repère par étape (celui où l'action est visible) et, pour chacun, le texte EXACT "
    "du bouton, menu ou champ sur lequel agir, recopié de ocr (ou lu sur l'aperçu). Puis "
    "rappelle meetings_get_recording avec la même vidéo et frames=[{at, highlight: [texte], "
    "crop?}] : tu recevras les images finales, encadrées en rouge, à citer par leur référence "
    "artifact:<id>. crop = [x0, y0, x1, y1] en millièmes de l'aperçu, pour zoomer sur une zone."
)
HOW_TO_USE_FRAMES = (
    "Images finales dans l'ordre de `images` (1 = première), chacune avec sa référence "
    "artifact:<id> ; frames[].image = rang de l'image du repère, frames[].link ouvre la vidéo "
    "à ce moment. Cite chaque image une fois, à l'étape de son repère. Cadres rouges autour "
    "des textes de frames[].encadres, numérotés dans l'ordre de highlight s'il y en a "
    "plusieurs (le texte du guide peut renvoyer à ces numéros). frames[].note signale un texte "
    "non encadré (introuvable, hors du recadrage, lu plusieurs fois) : corrige d'après les "
    "textes proposés et rappelle pour ce repère seulement, ou garde l'image sans cadre. Ne "
    "décris jamais un écran que tu ne vois pas."
)


@tool(
    description=(
        "Get the video of a Teams meeting recording or of any video file in OneDrive/SharePoint: "
        "its Stream link, duration, a poster image and, for each timestamp in `at` (up to "
        f"{MAX_FRAMES}), a frame of the video at that moment plus a Stream link that starts "
        "there. Identify the video by event_id (meetings_list_with_transcripts) or join_url for a "
        "scheduled meeting, or by drive_id + item_id for the video file itself (impromptu call, "
        "uploaded video): these come from stream_transcript, from the "
        "ADHOC_CALL_TRANSCRIPT_UNAVAILABLE error of meetings_get_transcript or from the file "
        "tools, and timestamps are then video time. Meeting recap card: one call with `at` (the "
        "timestamps of the notes). Step-by-step guide: two calls. First `preview: true` with the "
        "candidate timestamps: for each, the text read on the shared screen and a small preview "
        "image that only you see (Teams interface removed). Then `frames`, one entry per step "
        "(`at`, the exact on-screen texts to box in red in `highlight`, optional `crop`): the "
        "final images to cite in the guide. Images come back as artifact references; frames are "
        "also shown to the model when the client allows it. Frames need download rights on the "
        "file (the organiser, for a meeting recording); otherwise you get the poster and links "
        "only. Call it after reading the transcript. "
        "Requires Calendars.Read, OnlineMeetings.Read, OnlineMeetingRecording.Read.All and Files.Read.All."
    ),
    annotations=READ_ONLY,
)
async def meetings_get_recording(params: GetRecordingInput, context: dict) -> dict:
    deadline = time.monotonic() + CALL_BUDGET_SECONDS
    token = context["access_token"]
    event_id, join_url = params.event_id.strip(), params.join_url.strip()
    drive_id, item_id = params.drive_id.strip(), params.item_id.strip()
    if bool(drive_id) != bool(item_id):
        return invalid_arguments(
            "drive_id et item_id vont ensemble (ceux de la vidéo, donnés par stream_transcript ou "
            "les outils de fichiers) ; sinon passer event_id ou join_url."
        )
    if not (drive_id or event_id or join_url):
        return invalid_arguments(
            "Donner event_id (meetings_list_with_transcripts), join_url, ou drive_id + item_id de la vidéo."
        )
    mode = "preview" if params.preview else ("frames" if params.frames else "at")
    trim = params.trim if params.trim is not None else mode != "at"
    clean = lambda raw: str(raw).strip("[] ")  # noqa: E731
    wanted: list[tuple[str, list[str], list[int]]]
    if mode == "at":
        wanted = [(raw, [], []) for raw in params.at]
    elif mode == "frames":
        wanted = [(f.at, f.highlight, f.crop) for f in params.frames]
        taken = {clean(f.at) for f in params.frames}
        wanted += [(raw, [], []) for raw in params.at if clean(raw) not in taken]
    else:  # preview : repères de at puis de frames, sans doublon ; highlight et crop attendront
        wanted = list(
            {
                clean(raw): (raw, [], []) for raw in [*params.at, *(f.at for f in params.frames)]
            }.values()
        )
    shots: list[_Shot] = []
    for raw, highlight, crop in wanted[:MAX_FRAMES]:
        sec = parse_stamp(raw)
        if sec is None:
            return invalid_arguments(f"Repère illisible : {raw!r} (attendu mm:ss ou h:mm:ss).")
        label = clean(raw)
        texts = [t.strip() for t in highlight if t and t.strip()]
        if len(texts) > MAX_HIGHLIGHTS or any(len(t) > MAX_HIGHLIGHT_CHARS for t in texts):
            return invalid_arguments(
                f"Repère {label} : au plus {MAX_HIGHLIGHTS} textes à encadrer, de "
                f"{MAX_HIGHLIGHT_CHARS} caractères au plus (le libellé exact lu à l'écran)."
            )
        box = None
        if crop:
            ok = (
                len(crop) == 4 and 0 <= crop[0] < crop[2] <= 1000 and 0 <= crop[1] < crop[3] <= 1000
            )
            if not ok or crop[2] - crop[0] < 50 or crop[3] - crop[1] < 50:
                return invalid_arguments(
                    f"crop invalide au repère {label} : [x0, y0, x1, y1] en millièmes de l'image "
                    "(0 à 1000), x0 < x1, y0 < y1, au moins 50 de large et de haut."
                )
            box = (crop[0], crop[1], crop[2], crop[3])
        shots.append(_Shot(label, sec, texts, box))
    ignored = [clean(raw) for raw, _, _ in wanted[MAX_FRAMES:]]

    if drive_id:
        video = await _file_video(token, drive_id, item_id)
    else:
        video = await _meeting_video(token, event_id, join_url, bool(shots))
    if isinstance(video, dict):
        return video
    if mode == "preview" and any(f.highlight or f.crop for f in params.frames):
        video.notes.append("preview : highlight et crop ne servent qu'à l'appel final avec frames.")
    return await _video_result(
        token, video, shots, ignored, mode=mode, trim=trim, deadline=deadline
    )


def _jpeg(img: Any, quality: int) -> bytes:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, "JPEG", quality=quality, optimize=True)
    return buf.getvalue()


def _ocr_cached(
    key: tuple, img: Any, rect: tuple, deadline: float, invert: bool = False
) -> tuple[list | None, str]:
    """Mots lus sur ``img`` (cache 10 min) ; (None, raison) si tesseract n'a pas pu lire."""
    from ms_graph_mcp import intrabot_captures as cap

    cache_key = (key, rect, invert)
    hit = _OCR_CACHE.get(cache_key)
    if hit is not None:
        return hit, ""
    remaining = deadline - time.monotonic()
    if remaining < OCR_MIN_SECONDS:
        return None, "temps dépassé"
    try:
        words = cap.ocr_words(img, timeout=remaining - 0.2, invert=invert)
    except cap.OcrError as exc:
        return None, str(exc)[:120]
    _OCR_CACHE.put(cache_key, words)
    return words, ""


def _highlight(
    img: Any, key: tuple, rect: tuple, shot: _Shot, area: tuple | None, deadline: float
) -> tuple[list, list[str], list[str]]:
    """Rectangles des textes de ``shot.highlight`` : ([(numéro, rectangle)], encadrés, notes)."""
    from ms_graph_mcp import intrabot_captures as cap

    words, why = _ocr_cached(key, img, rect, deadline)
    if words is None:
        return [], [], [f"cadres non dessinés ({why})"]
    numbered = len(shot.highlight) > 1
    found: dict[int, tuple] = {}
    near: dict[int, list[str]] = {}
    counts: dict[int, int] = {}
    for num, text in enumerate(shot.highlight, 1):
        match, count, close = cap.find_text(words, text, area)
        if match:
            found[num], counts[num] = match.box, count
        else:
            near[num] = close
    if near:  # texte clair sur fond foncé (bouton plein, bandeau) : seconde lecture inversée
        inverted, _ = _ocr_cached(key, img, rect, deadline, invert=True)
        for num in list(near):
            match, count, close = cap.find_text(inverted or [], shot.highlight[num - 1], area)
            if match:
                found[num], counts[num] = match.box, count
                del near[num]
    notes: list[str] = []
    for num, close in near.items():
        hint = f" (textes proches lus : {', '.join(f'« {c} »' for c in close)})" if close else ""
        notes.append(f"highlight introuvable : « {shot.highlight[num - 1]} »{hint}")
    for num, box in found.items():
        text = shot.highlight[num - 1]
        if area and not (
            box[0] >= area[0] and box[1] >= area[1] and box[2] <= area[2] and box[3] <= area[3]
        ):
            notes.append(f"« {text} » est hors du recadrage : élargir crop")
        if counts[num] > 1:
            where = "celui de la zone crop" if area else "le plus haut à gauche"
            notes.append(
                f"« {text} » lu {counts[num]} fois : {where} est encadré (préciser avec crop si besoin)"
            )
    boxes = sorted(found.items())
    labels = [
        f"{num}. {shot.highlight[num - 1]}" if numbered else shot.highlight[num - 1]
        for num, _ in boxes
    ]
    return [(num, box) for num, box in boxes], labels, notes


def _render(mode: str, shot: _Shot, frame: dict, key: tuple, trim: bool, deadline: float) -> dict:
    """Image d'un repère selon le mode : {"jpeg", "audience", "row"}."""
    from PIL import Image

    from ms_graph_mcp import intrabot_captures as cap

    img = Image.open(io.BytesIO(frame["jpeg"])).convert("RGB")
    scale = img.height / 1080
    row: dict[str, Any] = {}
    rect = cap.detect_screen(img) if trim else None
    if trim:
        row["detoure"] = rect is not None
    if rect:
        img = img.crop(rect)
    rect_key = rect or (0, 0, img.width, img.height)
    if mode == "preview":
        words, why = _ocr_cached(key, img, rect_key, deadline)
        row["ocr"] = cap.ocr_text(words) if words is not None else ""
        if words is None:
            row["note"] = f"texte non lu ({why})"
        img.thumbnail((PREVIEW_WIDTH, PREVIEW_WIDTH), Image.Resampling.LANCZOS)
        return {"jpeg": _jpeg(img, PREVIEW_JPEG_QUALITY), "audience": PREVIEW_AUDIENCE, "row": row}
    notes: list[str] = []
    area = cap.crop_box(img.size, shot.crop) if shot.crop else None
    if shot.highlight:
        boxes, labels, notes = _highlight(img, key, rect_key, shot, area, deadline)
        if boxes:
            img = cap.draw_highlights(img, boxes, scale, numbered=len(shot.highlight) > 1)
        row["encadres"] = labels
    if area:
        img = img.crop(area)
    if notes:
        row["note"] = " ; ".join(notes)
    img.thumbnail((FRAME_WIDTH, FRAME_WIDTH), Image.Resampling.LANCZOS)
    return {"jpeg": _jpeg(img, FRAME_JPEG_QUALITY), "audience": FRAME_AUDIENCE, "row": row}


def _render_all(
    mode: str,
    shots: list[_Shot],
    frames: list[dict],
    keys: list[tuple],
    trim: bool,
    deadline: float,
) -> list[dict]:
    """Rendu des repères en parallèle (tesseract tourne en sous-processus, Pillow libère le GIL)."""

    def one(args: tuple[_Shot, dict, tuple]) -> dict:
        shot, frame, key = args
        if not frame.get("jpeg"):
            return {"error": frame.get("error", "")}
        try:
            return _render(mode, shot, frame, key, trim, deadline)
        except Exception as exc:  # noqa: BLE001 — une image ratée n'arrête pas les autres
            return {"error": f"{type(exc).__name__}: {exc}"[:160]}

    with ThreadPoolExecutor(max_workers=OCR_WORKERS) as pool:
        return list(pool.map(one, zip(shots, frames, keys)))


async def _video_result(
    token: str,
    video: _Video,
    shots: list[_Shot],
    ignored: list[str],
    *,
    mode: str = "at",
    trim: bool = False,
    deadline: float | None = None,
) -> dict:
    """Miniature, vignettes aux repères et liens Stream : commun aux deux chemins.

    ``mode`` : "at" (miniature + vignettes, carte compte rendu), "preview" (texte lu +
    aperçus pour le modèle seul) ou "frames" (images finales d'un guide)."""
    if deadline is None:
        deadline = time.monotonic() + CALL_BUDGET_SECONDS
    base, item, web_url, shift = video.base, video.item, video.web_url, video.shift
    media = item.get("video") or {}
    notes = list(video.notes)
    if ignored:
        shown = ", ".join(ignored[:10]) + (" …" if len(ignored) > 10 else "")
        notes.append(
            f"Au plus {MAX_FRAMES} vignettes par appel : repères ignorés {shown} "
            "(les demander dans un second appel)."
        )

    images: list[dict] = []
    labels: list[str] = []
    if mode == "at":  # la miniature sert la carte compte rendu, pas le guide
        try:
            thumbs = await mt._get(token, f"{base}/thumbnails", params={"$select": POSTER_SIZE})
            poster_url = (((thumbs.get("value") or [{}])[0]).get(POSTER_SIZE) or {}).get("url", "")
            poster = await _fetch_thumbnail(poster_url) if poster_url else None
        except (mt.GraphError, httpx.HTTPError):
            poster = None
        if poster:
            # Sans audience : affichée à l'utilisateur seulement.
            images.append({"data": base64.b64encode(poster).decode(), "mimeType": "image/jpeg"})
            labels.append("miniature")
        else:
            notes.append("Miniature indisponible.")

    frames_out: list[dict] = []
    download_url, refused = ("", None)
    if shots:
        try:
            download_url, refused = await _download_url(token, base)
        except httpx.HTTPError as exc:
            refused = 0
            notes.append(f"Téléchargement impossible : {type(exc).__name__}"[:120])
    if shots and not download_url:
        notes.append(
            "Vignettes indisponibles : Microsoft ne laisse télécharger l'enregistrement qu'à "
            "l'organisateur. Utiliser la miniature et les liens."
            if refused in (401, 403)
            else f"Vignettes indisponibles (téléchargement refusé, HTTP {refused}). "
            "Utiliser la miniature et les liens."
        )
    elif shots:
        targets = [max(0.0, s.sec + shift) for s in shots]
        video_key = (base, int(item.get("size") or 0))
        keys = [(*video_key, round(t, 2)) for t in targets]
        extract_deadline = min(
            time.monotonic() + FRAME_BUDGET_SECONDS, deadline - RENDER_RESERVE_SECONDS
        )
        grabbed, downloaded, hits, error = await asyncio.to_thread(
            _grab_frames,
            video_key,
            download_url,
            targets,
            extract_deadline,
        )
        if error and not hits:
            notes.append(f"Vignettes indisponibles : {error}"[:200])
        else:
            if error:
                notes.append(f"Lecture de la vidéo interrompue : {error}"[:200])
            rendered = await asyncio.to_thread(
                _render_all, mode, shots, grabbed, keys, trim, deadline
            )
            for shot, frame, out in zip(shots, grabbed, rendered):
                row: dict[str, Any] = {"at": shot.label}
                if mode != "preview":
                    row["link"] = stream_link(web_url, shot.sec + shift) if web_url else ""
                if out.get("jpeg"):
                    images.append(
                        {
                            "data": base64.b64encode(out["jpeg"]).decode(),
                            "mimeType": "image/jpeg",
                            "audience": list(out["audience"]),
                        }
                    )
                    labels.append(f"aperçu {shot.label}" if mode == "preview" else shot.label)
                    row["image"] = len(images)
                    row.update(out["row"])
                else:
                    row["error"] = out.get("error") or frame.get("error", "")
                frames_out.append(row)
            if downloaded:
                notes.append(
                    f"{round(downloaded / 1_048_576)} Mo lus sur {round((item.get('size') or 0) / 1_048_576)} Mo."
                )
            elif hits:
                notes.append(
                    "Images reprises d'un appel précédent (gardées 10 min) : vidéo non relue."
                )
            if trim:
                kept = [r["at"] for r in frames_out if r.get("detoure") is False]
                done = sum(1 for r in frames_out if r.get("detoure"))
                if done or kept:
                    notes.append(
                        f"Interface Teams retirée sur {done} image(s)"
                        + (
                            f" ; image entière (écran partagé non reconnu avec certitude) : {', '.join(kept)}"
                            if kept
                            else ""
                        )
                        + "."
                    )
    if shots and not frames_out:
        frames_out = [
            {"at": s.label, "link": stream_link(web_url, s.sec + shift) if web_url else ""}
            for s in shots
        ]

    out: dict[str, Any] = {
        "subject": video.subject,
        "recording": {
            "name": item.get("name", ""),
            "web_url": web_url,
            "duration": mt.format_offset((media.get("duration") or 0) / 1000)
            if media.get("duration")
            else "",
            "created": mt.local_str(mt.parse_graph_datetime(item.get("createdDateTime", ""))),
        },
        "offset_seconds": round(shift),
        "images": labels,
        "frames": frames_out,
        "how_to_use": {"preview": HOW_TO_USE_PREVIEW, "frames": HOW_TO_USE_FRAMES}.get(
            mode, HOW_TO_USE_AT
        ),
    }
    if notes:
        out["notes"] = notes
    if images:
        out["_images"] = images
    return out
