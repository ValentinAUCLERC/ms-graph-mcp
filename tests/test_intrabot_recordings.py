"""Tests de meetings_get_recording (miniature, vignettes, liens Stream), au build de l'image.

Graph est simulé par httpx.MockTransport ; la vidéo est un vrai MP4 H.264 généré
ici avec PyAV, servi par plages HTTP comme le fait OneDrive.
"""

from __future__ import annotations

import asyncio
import base64
import io
import json
import sys
import time
import unittest
import urllib.parse

import av
import httpx
from PIL import Image
from test_intrabot_meetings import (
    CTX,
    MEETING_ID,
    TRANSCRIPTS,
    FakeGraph,
    event,
    forbidden,
    join_url,
)
from ui_fixtures import MENU_LABELS, SCREEN_SIZE, make_text_mp4, red_pixels, ui_screen

from ms_graph_mcp import intrabot_captures as cap
from ms_graph_mcp import intrabot_meetings as mt
from ms_graph_mcp import intrabot_recordings as rec
from ms_graph_mcp.allowlists import READ_TOOL_NAME_SET
from ms_graph_mcp.tooling import get_registry

PALETTE = [
    (220, 40, 40),
    (40, 200, 60),
    (40, 80, 220),
    (230, 210, 40),
    (40, 210, 210),
    (210, 40, 210),
]
FPS = 10


def make_mp4(seconds: int = 24, size: tuple[int, int] = (320, 180)) -> bytes:
    """Une couleur par seconde (PALETTE), bruit pour grossir le fichier, image clé toutes les 2 s."""
    buf = io.BytesIO()
    with av.open(buf, mode="w", format="mp4") as container:
        stream = container.add_stream("libx264", rate=FPS)
        stream.width, stream.height = size
        stream.pix_fmt = "yuv420p"
        stream.options = {"g": str(FPS * 2), "preset": "ultrafast"}
        for i in range(seconds * FPS):
            color = Image.new("RGB", size, PALETTE[(i // FPS) % len(PALETTE)])
            noise = Image.effect_noise(size, 90).convert("RGB")
            frame = av.VideoFrame.from_image(Image.blend(color, noise, 0.25))
            for packet in stream.encode(frame):
                container.mux(packet)
        for packet in stream.encode():
            container.mux(packet)
    return buf.getvalue()


VIDEO = make_mp4()


def dominant(jpeg: bytes) -> tuple[int, int, int]:
    img = Image.open(io.BytesIO(jpeg)).convert("RGB").resize((1, 1), Image.Resampling.BOX)
    return img.getpixel((0, 0))


def close_to(rgb, ref, tol=70) -> bool:
    return all(abs(a - b) <= tol for a, b in zip(rgb, ref))


class RangeServer:
    def __init__(self, data: bytes, status_when_no_range: int = 200):
        self.data = data
        self.requests: list[httpx.Request] = []

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.requests.append(request)
        rng = request.headers.get("range", "")
        start, end = rng.removeprefix("bytes=").split("-")
        start, end = int(start), min(int(end), len(self.data) - 1)
        if start >= len(self.data):
            return httpx.Response(416)
        return httpx.Response(
            206,
            content=self.data[start : end + 1],
            headers={"Content-Range": f"bytes {start}-{end}/{len(self.data)}"},
        )

    def install(self) -> None:
        transport = httpx.MockTransport(self.handler)
        rec._sync_client = lambda **kw: httpx.Client(transport=transport, **kw)


def run(coro):
    return asyncio.run(coro)


class HelpersTest(unittest.TestCase):
    def test_parse_stamp(self):
        self.assertEqual(rec.parse_stamp("04:40"), 280)
        self.assertEqual(rec.parse_stamp("[1:02:03]"), 3723)
        self.assertEqual(rec.parse_stamp("95"), 95)
        self.assertIsNone(rec.parse_stamp("4h40"))

    def test_stream_link_starts_at_time(self):
        link = rec.stream_link(
            "https://x-my.sharepoint.com/personal/a/Documents/Recordings/R%C3%A9union.mp4", 280.6
        )
        parts = urllib.parse.urlsplit(link)
        self.assertEqual(parts.path, "/personal/a/_layouts/15/stream.aspx")
        query = urllib.parse.parse_qs(parts.query)
        self.assertEqual(query["id"], ["/personal/a/Documents/Recordings/Réunion.mp4"])
        nav = json.loads(base64.b64decode(query["nav"][0]))
        self.assertEqual(nav["playbackOptions"], {"startTimeInSeconds": 280})
        self.assertEqual(nav["referralInfo"]["referralApp"], "StreamWebApp")
        # Déjà une page Stream, ou chemin inconnu : gardé tel quel.
        page = "https://x-my.sharepoint.com/personal/a/_layouts/15/stream.aspx?id=%2Fpersonal%2Fa%2Fr.mp4"
        self.assertTrue(rec.stream_link(page, 1).startswith(page + "&nav="))
        self.assertTrue(
            rec.stream_link("https://x.sharepoint.com/a.mp4", 1).startswith(
                "https://x.sharepoint.com/a.mp4?nav="
            )
        )

    def test_pick_recording_file_takes_the_occurrence(self):
        start = mt.parse_graph_datetime("2026-11-10T13:00:00Z")
        end = mt.parse_graph_datetime("2026-11-10T14:00:00Z")
        items = [
            {
                "name": "Présentation Youtrack-20261103_140102-Enregistrement de la réunion.mp4",
                "createdDateTime": "2026-11-03T13:01:02Z",
                "id": "OLD",
            },
            {
                "name": "Présentation Youtrack-20261110_140213-Enregistrement de la réunion.mp4",
                "createdDateTime": "2026-11-10T13:02:13Z",
                "id": "GOOD",
            },
            {
                "name": "Démo client-20261110_140500.mp4",
                "createdDateTime": "2026-11-10T13:05:00Z",
                "id": "OTHER",
            },
        ]
        self.assertEqual(
            rec.pick_recording_file(items, "Présentation Youtrack", start, end)["id"], "GOOD"
        )
        self.assertIsNone(rec.pick_recording_file(items[:1], "Présentation Youtrack", start, end))


class IgnoredRangeServer(RangeServer):
    """Serveur qui ignore Range et renvoie tout le fichier (200)."""

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.requests.append(request)
        return httpx.Response(200, content=self.data)


class FramesTest(unittest.TestCase):
    def test_server_ignoring_range_is_refused_without_full_read(self):
        IgnoredRangeServer(VIDEO).install()
        with self.assertRaises(OSError) as ctx:
            rec.RangeReader("https://x-my.sharepoint.com/dl", block=16 * 1024)
        self.assertIn("Range", str(ctx.exception))

    def test_frames_by_http_range_without_full_download(self):
        server = RangeServer(VIDEO)
        server.install()
        reader = rec.RangeReader("https://x-my.sharepoint.com/dl?tempauth=t", block=16 * 1024)
        try:
            frames = rec.extract_frames(reader, [5.0, 17.0, 999.0])
            downloaded = reader.downloaded
        finally:
            reader.close()
        self.assertTrue(
            close_to(dominant(frames[0]["jpeg"]), PALETTE[5 % 6]), dominant(frames[0]["jpeg"])
        )
        self.assertTrue(
            close_to(dominant(frames[1]["jpeg"]), PALETTE[17 % 6]), dominant(frames[1]["jpeg"])
        )
        self.assertAlmostEqual(frames[0]["time"], 5.0, delta=0.15)
        self.assertIn("fin de l'enregistrement", frames[2]["error"])
        self.assertLess(downloaded, len(VIDEO) * 0.6)  # pas de téléchargement complet
        self.assertTrue(all("authorization" not in r.headers for r in server.requests))
        width, height = Image.open(io.BytesIO(frames[0]["jpeg"])).size
        self.assertLessEqual(max(width, height), rec.FRAME_WIDTH)

    def test_vignette_a_la_resolution_native_d_un_enregistrement_1080p(self):
        # À 480 px, le texte d'un écran partagé était illisible (guide illustré, Word).
        hd = make_mp4(seconds=2, size=(1920, 1080))
        frames = rec.extract_frames(io.BytesIO(hd), [1.0])
        self.assertEqual(Image.open(io.BytesIO(frames[0]["jpeg"])).size, (1920, 1080))


class GetRecordingTest(unittest.TestCase):
    DOWNLOAD = (
        "https://intrapolefr-my.sharepoint.com/personal/v/_layouts/15/download.aspx?tempauth=t"
    )
    WEB = "https://intrapolefr-my.sharepoint.com/personal/v/Documents/Recordings/Pr%C3%A9sentation.mp4"

    def setUp(self):
        rec._FRAME_CACHE.clear()  # images gardées 10 min entre appels : chaque test repart de la vidéo
        self.g = FakeGraph()
        self.g.install()
        RangeServer(VIDEO).install()
        self.g.on(
            "/me/events/EV1=",
            event(
                "EV1=",
                "Présentation Youtrack",
                "2026-11-10T13:00:00.0000000",
                "2026-11-10T14:00:00.0000000",
                join_url(),
            ),
        )
        self.g.on(TRANSCRIPTS, {"value": [{"id": "T1", "createdDateTime": "2026-11-10T13:01:12Z"}]})
        self.g.on(
            f"/me/onlineMeetings/{MEETING_ID}/recordings",
            {"value": [{"id": "R1", "createdDateTime": "2026-11-10T13:01:10Z"}]},
        )
        self.g.routes[("POST", "/search/query")] = {
            "value": [
                {
                    "hitsContainers": [
                        {
                            "hits": [
                                {
                                    "resource": {
                                        "id": "ITEM",
                                        "name": "Présentation Youtrack-20261110_140110-Enregistrement de la réunion.mp4",
                                        "createdDateTime": "2026-11-10T13:01:10Z",
                                        "webUrl": self.WEB,
                                        "parentReference": {"driveId": "b!DRIVE"},
                                    }
                                },
                            ]
                        }
                    ]
                }
            ]
        }
        # Comme en prod : pas de @microsoft.graph.downloadUrl dans l'item, /content → 302.
        self.item = {
            "id": "ITEM",
            "name": "r.mp4",
            "webUrl": self.WEB,
            "size": len(VIDEO),
            "video": {"duration": 24000},
            "createdDateTime": "2026-11-10T13:01:10Z",
        }
        self.g.on("/drives/b!DRIVE/items/ITEM", self.item)
        self.g.on(
            "/drives/b!DRIVE/items/ITEM/content",
            lambda r: httpx.Response(302, headers={"location": self.DOWNLOAD}),
        )
        poster = io.BytesIO()
        Image.new("RGB", (64, 36), (10, 10, 10)).save(poster, "JPEG")
        self.g.on(
            "/drives/b!DRIVE/items/ITEM/thumbnails",
            {"value": [{"c640x360": {"url": "https://intrapolefr-my.sharepoint.com/thumb.jpg"}}]},
        )
        self.g.on(
            "/thumb.jpg",
            httpx.Response(200, content=poster.getvalue(), headers={"content-type": "image/jpeg"}),
        )

    def test_poster_thumbnails_and_links(self):
        res = run(
            rec.meetings_get_recording(
                rec.GetRecordingInput(event_id="EV1=", at=["00:03", "[00:15]"]), CTX
            )
        )
        self.assertEqual(res["images"], ["miniature", "00:03", "00:15"])
        self.assertEqual(len(res["_images"]), 3)
        self.assertEqual(
            res["offset_seconds"], 2
        )  # transcription démarrée 2 s après l'enregistrement
        self.assertEqual([f["image"] for f in res["frames"]], [2, 3])
        # 00:03 de transcription = 5 s de vidéo → couleur de la 5e seconde.
        frame = base64.b64decode(res["_images"][1]["data"])
        self.assertTrue(close_to(dominant(frame), PALETTE[5]), dominant(frame))
        nav = urllib.parse.parse_qs(urllib.parse.urlsplit(res["frames"][0]["link"]).query)["nav"][0]
        self.assertEqual(
            json.loads(base64.b64decode(nav))["playbackOptions"]["startTimeInSeconds"], 5
        )
        self.assertEqual(res["recording"]["duration"], "00:24")
        self.assertNotIn("tempauth", json.dumps(res["frames"]) + json.dumps(res["recording"]))
        query = json.loads(next(r for r in self.g.calls if r.method == "POST").content)
        self.assertIn("filetype:mp4", query["requests"][0]["query"]["queryString"])

    def test_invitee_gets_poster_and_links_only(self):
        self.g.on("/drives/b!DRIVE/items/ITEM/content", lambda r: forbidden())
        res = run(
            rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=["00:03"]), CTX)
        )
        self.assertEqual(res["images"], ["miniature"])
        self.assertTrue(res["frames"][0]["link"].startswith(rec.stream_page(self.WEB) + "&nav="))
        self.assertIn("organisateur", " ".join(res["notes"]))

    def test_without_recordings_permission_assumes_alignment(self):
        self.g.on(f"/me/onlineMeetings/{MEETING_ID}/recordings", lambda r: forbidden())
        res = run(
            rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=["00:03"]), CTX)
        )
        self.assertEqual(res["offset_seconds"], 0)
        self.assertIn("OnlineMeetingRecording.Read.All", " ".join(res["notes"]))

    def test_no_recording(self):
        self.g.routes[("POST", "/search/query")] = {"value": []}
        res = run(rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1="), CTX))
        self.assertEqual(res["error"], "NO_RECORDING")

    def test_bad_stamp(self):
        res = run(
            rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=["4h40"]), CTX)
        )
        self.assertEqual(res["error"], "INVALID_ARGUMENTS")

    def test_download_url_outside_sharepoint_is_not_followed(self):
        self.g.on(
            "/drives/b!DRIVE/items/ITEM/content",
            lambda r: httpx.Response(302, headers={"location": "https://evil.example/video.mp4"}),
        )
        res = run(
            rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=["00:03"]), CTX)
        )
        self.assertEqual(res["images"], ["miniature"])
        self.assertIn("HTTP 302", " ".join(res["notes"]))

    def test_content_redirect_is_not_followed_by_graph_client(self):
        run(rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=["00:03"]), CTX))
        content = [r for r in self.g.calls if r.url.path.endswith("/content")]
        self.assertEqual(len(content), 1)
        self.assertEqual(content[0].headers["authorization"], "Bearer tok")
        self.assertFalse(
            any(
                r.url.host.endswith("sharepoint.com") and "download" in r.url.path
                for r in self.g.calls
            )
        )

    def test_event_path_graph_calls_unchanged(self):
        """Chemin event_id : mêmes appels Graph, dans le même ordre, qu'avant drive_id/item_id."""
        run(rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=["00:03"]), CTX))
        graph = [
            (r.method, FakeGraph._path(r))
            for r in self.g.calls
            if r.url.host == "graph.microsoft.com"
        ]
        self.assertEqual(
            graph,
            [
                ("GET", "/me/events/EV1="),
                ("GET", TRANSCRIPTS),
                ("GET", f"/me/onlineMeetings/{MEETING_ID}/recordings"),
                ("POST", "/search/query"),
                ("GET", "/drives/b!DRIVE/items/ITEM"),
                ("GET", "/drives/b!DRIVE/items/ITEM/thumbnails"),
                ("GET", "/drives/b!DRIVE/items/ITEM/content"),
            ],
        )
        item = next(r for r in self.g.calls if FakeGraph._path(r) == "/drives/b!DRIVE/items/ITEM")
        self.assertEqual(item.url.params["$select"], "id,name,webUrl,size,video,createdDateTime")

    def test_twenty_stamps_kept_and_the_21st_ignored_with_a_note(self):
        stamps = [f"00:{s:02d}" for s in range(21)]
        res = run(
            rec.meetings_get_recording(rec.GetRecordingInput(event_id="EV1=", at=stamps), CTX)
        )
        self.assertEqual(rec.MAX_FRAMES, 20)
        self.assertEqual([f["at"] for f in res["frames"]], stamps[:20])
        self.assertEqual(res["images"], ["miniature", *stamps[:20]])
        self.assertEqual(len(res["_images"]), 21)
        self.assertIn("00:20", " ".join(res["notes"]))
        # Texte rendu au modèle (sans les images) sous les 28k caractères, liens Stream compris.
        text = json.dumps({k: v for k, v in res.items() if k != "_images"}, ensure_ascii=False)
        self.assertLess(len(text), 28_000)


class GetRecordingByFileTest(unittest.TestCase):
    """drive_id + item_id : la vidéo elle-même (appel improvisé, vidéo déposée)."""

    # Identifiants réels de « Installation Client PGS-HOST.mp4 » (le « ! » doit être encodé).
    DRIVE = "b!DC-1f36sgkqCJ8flxMGFCjKxTber-6RFoWdtfF9ddXtF0MeK4C63Qpx-rilXWlB1"
    ITEM = "01GUTYYWHMP64HPDJHRNBKZ7CZAJXXC43T"
    DOWNLOAD = (
        "https://intrapolefr-my.sharepoint.com/personal/v/_layouts/15/download.aspx?tempauth=t"
    )
    WEB = (
        "https://intrapolefr-my.sharepoint.com/personal/v_auclerc_intrapole_fr/Documents/"
        "Enregistrements/Installation%20Client%20PGS-HOST.mp4"
    )

    def setUp(self):
        rec._FRAME_CACHE.clear()
        self.g = FakeGraph()
        self.g.install()
        RangeServer(VIDEO).install()
        self.base = f"/drives/{self.DRIVE}/items/{self.ITEM}"
        self.item = {
            "id": self.ITEM,
            "name": "Installation Client PGS-HOST.mp4",
            "webUrl": self.WEB,
            "size": len(VIDEO),
            "file": {"mimeType": "video/mp4"},
            "video": {"duration": 24000},
            "createdDateTime": "2026-12-12T09:00:00Z",
        }
        self.g.on(self.base, lambda r: self.item)
        self.g.on(
            f"{self.base}/content",
            lambda r: httpx.Response(302, headers={"location": self.DOWNLOAD}),
        )
        poster = io.BytesIO()
        Image.new("RGB", (64, 36), (10, 10, 10)).save(poster, "JPEG")
        self.g.on(
            f"{self.base}/thumbnails",
            {"value": [{"c640x360": {"url": "https://intrapolefr-my.sharepoint.com/thumb.jpg"}}]},
        )
        self.g.on(
            "/thumb.jpg",
            httpx.Response(200, content=poster.getvalue(), headers={"content-type": "image/jpeg"}),
        )

    def call(self, **kw):
        return run(rec.meetings_get_recording(rec.GetRecordingInput(**kw), CTX))

    def graph_paths(self) -> list[str]:
        return [FakeGraph._path(r) for r in self.g.calls if r.url.host == "graph.microsoft.com"]

    def test_file_ids_skip_event_and_search(self):
        res = self.call(drive_id=self.DRIVE, item_id=self.ITEM, at=["00:05", "[00:17]"])
        self.assertNotIn("error", res)
        paths = self.graph_paths()
        self.assertFalse(
            [p for p in paths if p.startswith("/me/") or p.startswith("/search")], paths
        )
        self.assertEqual(paths, [self.base, f"{self.base}/thumbnails", f"{self.base}/content"])
        # Identifiants encodés dans le chemin (« ! » → %21), jamais collés bruts.
        raw = next(r for r in self.g.calls if FakeGraph._path(r) == self.base).url.raw_path.decode()
        self.assertTrue(raw.startswith("/v1.0/drives/b%21DC-1f36sgkq"), raw)
        self.assertEqual(res["subject"], "Installation Client PGS-HOST")
        self.assertEqual(res["recording"]["name"], "Installation Client PGS-HOST.mp4")
        self.assertEqual(res["recording"]["web_url"], self.WEB)
        self.assertEqual(res["recording"]["duration"], "00:24")
        # Repères relatifs à la vidéo : aucun décalage, ni note sur le début d'enregistrement.
        self.assertEqual(res["offset_seconds"], 0)
        self.assertNotIn(
            "OnlineMeetingRecording", json.dumps(res.get("notes", []), ensure_ascii=False)
        )
        self.assertEqual(res["images"], ["miniature", "00:05", "00:17"])
        for stamp, idx in ((5, 1), (17, 2)):
            frame = base64.b64decode(res["_images"][idx]["data"])
            self.assertTrue(close_to(dominant(frame), PALETTE[stamp % 6]), (stamp, dominant(frame)))
        nav = urllib.parse.parse_qs(urllib.parse.urlsplit(res["frames"][0]["link"]).query)["nav"][0]
        self.assertEqual(
            json.loads(base64.b64decode(nav))["playbackOptions"]["startTimeInSeconds"], 5
        )
        self.assertNotIn("tempauth", json.dumps(res["frames"]) + json.dumps(res["recording"]))

    def test_ids_with_reserved_characters_stay_in_the_path_segment(self):
        self.g.on("/drives/D/items/A/B", lambda r: self.item)
        self.call(drive_id="D", item_id="A/B")
        raw = self.g.calls[0].url.raw_path.decode().split("?")[0]
        self.assertEqual(raw, "/v1.0/drives/D/items/A%2FB")

    def test_only_one_id_is_refused(self):
        for kw in (
            {"drive_id": self.DRIVE},
            {"item_id": self.ITEM},
            {"event_id": "EV1=", "item_id": self.ITEM},
        ):
            res = self.call(**kw, at=["00:05"])
            self.assertEqual(res["error"], "INVALID_ARGUMENTS", kw)
            self.assertIn("drive_id", res["message"])
            self.assertIn("item_id", res["message"])
        self.assertEqual(self.g.calls, [])

    def test_non_video_file_is_refused(self):
        self.item = {
            "id": self.ITEM,
            "name": "Compte rendu.pdf",
            "webUrl": "https://x.sharepoint.com/cr.pdf",
            "file": {"mimeType": "application/pdf"},
        }
        res = self.call(drive_id=self.DRIVE, item_id=self.ITEM, at=["00:05"])
        self.assertEqual(res["error"], "NOT_A_VIDEO")
        self.assertFalse(res["retryable"])
        self.assertIn("Compte rendu.pdf", res["message"])
        self.assertEqual(self.graph_paths(), [self.base])  # ni miniature ni téléchargement
        # Dossier : pas de facette file.
        self.item = {"id": self.ITEM, "name": "Enregistrements", "folder": {"childCount": 3}}
        self.assertEqual(self.call(drive_id=self.DRIVE, item_id=self.ITEM)["error"], "NOT_A_VIDEO")

    def test_video_mime_without_video_facet_is_accepted(self):
        self.item.pop("video")
        res = self.call(drive_id=self.DRIVE, item_id=self.ITEM)
        self.assertNotIn("error", res)
        self.assertEqual(res["recording"]["duration"], "")

    def test_missing_file(self):
        self.g.on(
            self.base,
            lambda r: httpx.Response(404, json={"error": {"code": "itemNotFound", "message": "x"}}),
        )
        res = self.call(drive_id=self.DRIVE, item_id=self.ITEM)
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertIn("drive_id", res["message"])

    def test_file_ids_win_over_event_id(self):
        res = self.call(event_id="EV1=", drive_id=self.DRIVE, item_id=self.ITEM)
        self.assertEqual(res["subject"], "Installation Client PGS-HOST")
        self.assertFalse(
            [p for p in self.graph_paths() if p.startswith("/me/") or p.startswith("/search")]
        )


class ServerImagesTest(unittest.TestCase):
    def test_images_become_mcp_image_blocks(self):
        from ms_graph_mcp import server

        result = server._success_result(
            {"a": "é", "_images": [{"data": "QUJD", "mimeType": "image/jpeg"}]}
        )
        self.assertEqual([c.type for c in result.content], ["text", "image"])
        self.assertEqual(json.loads(result.content[0].text), {"a": "é"})
        # Sur le fil JSON-RPC (alias camelCase), ce que lit Intrabot (tool-content.ts).
        wire = result.model_dump(by_alias=True, mode="json", exclude_none=True)
        self.assertEqual(
            wire["content"][1], {"type": "image", "data": "QUJD", "mimeType": "image/jpeg"}
        )

    def test_image_audience_becomes_mcp_annotation(self):
        """`audience` d'une entrée de `_images` → annotations.audience du bloc image (spec MCP)."""
        from ms_graph_mcp import server

        result = server._success_result(
            {
                "_images": [
                    {"data": "QUJD", "mimeType": "image/jpeg"},
                    {"data": "REVG", "mimeType": "image/jpeg", "audience": ["user", "assistant"]},
                    {
                        "data": "R0hJ",
                        "mimeType": "image/jpeg",
                        "audience": ["robot"],
                    },  # valeur hors spec : ignorée
                ]
            }
        )
        wire = result.model_dump(by_alias=True, mode="json", exclude_none=True)["content"]
        self.assertEqual(wire[1], {"type": "image", "data": "QUJD", "mimeType": "image/jpeg"})
        self.assertEqual(
            wire[2],
            {
                "type": "image",
                "data": "REVG",
                "mimeType": "image/jpeg",
                "annotations": {"audience": ["user", "assistant"]},
            },
        )
        self.assertNotIn("annotations", wire[3])
        # La clé audience ne fuit pas dans le texte rendu au modèle.
        self.assertNotIn("audience", result.content[0].text)

    def test_recording_marks_frames_for_the_model_not_the_poster(self):
        g = FakeGraph()
        g.install()
        RangeServer(VIDEO).install()
        base = "/drives/D/items/I"
        g.on(
            base,
            {
                "id": "I",
                "name": "v.mp4",
                "webUrl": "https://x-my.sharepoint.com/personal/a/v.mp4",
                "file": {"mimeType": "video/mp4"},
                "video": {"duration": 24000},
            },
        )
        g.on(
            f"{base}/content",
            lambda r: httpx.Response(302, headers={"location": GetRecordingTest.DOWNLOAD}),
        )
        poster = io.BytesIO()
        Image.new("RGB", (64, 36), (10, 10, 10)).save(poster, "JPEG")
        g.on(
            f"{base}/thumbnails",
            {"value": [{"c640x360": {"url": "https://x-my.sharepoint.com/thumb.jpg"}}]},
        )
        g.on(
            "/thumb.jpg",
            httpx.Response(200, content=poster.getvalue(), headers={"content-type": "image/jpeg"}),
        )
        res = run(
            rec.meetings_get_recording(
                rec.GetRecordingInput(drive_id="D", item_id="I", at=["00:05"]), CTX
            )
        )
        self.assertEqual(res["images"], ["miniature", "00:05"])
        self.assertNotIn("audience", res["_images"][0])  # miniature : utilisateur seulement
        self.assertEqual(res["_images"][1]["audience"], ["user", "assistant"])

    def test_recording_tool_listed(self):
        self.assertIn("meetings_get_recording", READ_TOOL_NAME_SET)
        self.assertEqual(
            get_registry().get("meetings_get_recording").fn.__module__,
            "ms_graph_mcp.intrabot_recordings",
        )


TEXT_VIDEO = (
    make_text_mp4()
)  # 1920×1080, mise en page Teams : « menu » de 0 à 2 s, puis « formulaire »
MENU_BOXES = ui_screen(MENU_LABELS)[1]


class GuideCapturesTest(unittest.TestCase):
    """Guide pas à pas : preview (texte lu + aperçus pour le modèle) puis frames (cadres, recadrage)."""

    DRIVE, ITEM = "b!GUIDE", "01GUIDE"
    DOWNLOAD = (
        "https://intrapolefr-my.sharepoint.com/personal/v/_layouts/15/download.aspx?tempauth=t"
    )
    WEB = "https://intrapolefr-my.sharepoint.com/personal/v/Documents/Enregistrements/Indisponibilit%C3%A9s.mp4"

    def setUp(self):
        rec._FRAME_CACHE.clear()
        rec._OCR_CACHE.clear()
        self.g = FakeGraph()
        self.g.install()
        self.server = RangeServer(TEXT_VIDEO)
        self.server.install()
        self.base = f"/drives/{self.DRIVE}/items/{self.ITEM}"
        self.g.on(
            self.base,
            {
                "id": self.ITEM,
                "name": "Indisponibilités.mp4",
                "webUrl": self.WEB,
                "size": len(TEXT_VIDEO),
                "file": {"mimeType": "video/mp4"},
                "video": {"duration": 4000},
            },
        )
        self.g.on(
            f"{self.base}/content",
            lambda r: httpx.Response(302, headers={"location": self.DOWNLOAD}),
        )
        poster = io.BytesIO()
        Image.new("RGB", (64, 36), (10, 10, 10)).save(poster, "JPEG")
        self.g.on(
            f"{self.base}/thumbnails",
            {"value": [{"c640x360": {"url": "https://intrapolefr-my.sharepoint.com/thumb.jpg"}}]},
        )
        self.g.on(
            "/thumb.jpg",
            httpx.Response(200, content=poster.getvalue(), headers={"content-type": "image/jpeg"}),
        )

    def call(self, **kw):
        return run(
            rec.meetings_get_recording(
                rec.GetRecordingInput(drive_id=self.DRIVE, item_id=self.ITEM, **kw), CTX
            )
        )

    def image(self, res, rank: int) -> Image.Image:
        return Image.open(io.BytesIO(base64.b64decode(res["_images"][rank - 1]["data"]))).convert(
            "RGB"
        )

    def graph_paths(self) -> list[str]:
        return [FakeGraph._path(r) for r in self.g.calls if r.url.host == "graph.microsoft.com"]

    def test_preview_texte_lu_et_apercus_pour_le_modele_seul(self):
        res = self.call(at=["00:01", "00:03"], preview=True)
        self.assertNotIn("error", res)
        # Ni miniature ni image pour l'utilisateur : pas d'appel thumbnails.
        self.assertEqual(self.graph_paths(), [self.base, f"{self.base}/content"])
        self.assertEqual(res["images"], ["aperçu 00:01", "aperçu 00:03"])
        self.assertEqual([i["audience"] for i in res["_images"]], [["assistant"], ["assistant"]])
        menu, form = res["frames"]
        self.assertIn("mes indisponibilit", cap.fold(menu["ocr"]))
        self.assertIn("prestations en cours", cap.fold(menu["ocr"]))
        self.assertIn("valider la demande", cap.fold(form["ocr"]))
        self.assertLessEqual(len(menu["ocr"]), cap.OCR_TEXT_LIMIT + 4)
        self.assertTrue(menu["detoure"])
        self.assertNotIn("link", menu)  # les liens viennent avec les images finales
        self.assertNotIn("Participant", menu["ocr"])  # galerie retirée avant lecture
        width, height = self.image(res, 1).size
        self.assertEqual(width, rec.PREVIEW_WIDTH)
        self.assertAlmostEqual(
            height, round(rec.PREVIEW_WIDTH * SCREEN_SIZE[1] / SCREEN_SIZE[0]), delta=3
        )
        self.assertIn("frames=[{at, highlight", res["how_to_use"])

    def test_frames_cadre_rouge_sur_le_texte_demande_sans_relire_la_video(self):
        self.call(at=["00:01"], preview=True)
        reads = len(self.server.requests)
        res = self.call(frames=[{"at": "00:01", "highlight": ["Mes indisponibilités"]}])
        self.assertEqual(len(self.server.requests), reads)  # images reprises du cache
        self.assertEqual(self.graph_paths().count(f"{self.base}/content"), 2)  # droit revérifié
        self.assertIn("reprises", " ".join(res["notes"]))
        self.assertEqual(res["images"], ["00:01"])
        self.assertEqual(res["_images"][0]["audience"], ["user", "assistant"])
        frame = res["frames"][0]
        self.assertEqual(frame["encadres"], ["Mes indisponibilités"])
        self.assertNotIn("note", frame)
        self.assertTrue(frame["link"].startswith(rec.stream_page(self.WEB)))
        img = self.image(res, 1)
        self.assertTrue(
            all(abs(a - b) <= 3 for a, b in zip(img.size, SCREEN_SIZE)), img.size
        )  # détourée, pleine résolution
        x0, y0, x1, y1 = MENU_BOXES["Mes indisponibilités"]
        cy, m = (y0 + y1) // 2, cap.HIGHLIGHT_MARGIN
        self.assertGreater(
            red_pixels(img, (x0 - m - 10, cy - 3, x0 - m + 6, cy + 3)), 3
        )  # trait gauche
        self.assertGreater(
            red_pixels(img, (x1 + m - 6, cy - 3, x1 + m + 10, cy + 3)), 3
        )  # trait droit
        self.assertEqual(red_pixels(img, (x0 + 2, y0 + 2, x1 - 2, y1 - 2)), 0)  # texte dégagé
        p = MENU_BOXES["Planning"]
        self.assertEqual(red_pixels(img, (p[0] - 30, p[1] - 30, p[2] + 30, p[3] + 30)), 0)

    def test_highlight_introuvable_image_sans_cadre_et_note(self):
        res = self.call(frames=[{"at": "00:01", "highlight": ["Supprimer le compte"]}])
        frame = res["frames"][0]
        self.assertTrue(
            frame["note"].startswith("highlight introuvable : « Supprimer le compte »"),
            frame["note"],
        )
        self.assertEqual(frame["encadres"], [])
        self.assertEqual(frame["image"], 1)
        self.assertEqual(red_pixels(self.image(res, 1)), 0)

    def test_deux_cadres_numerotes_et_recadrage(self):
        res = self.call(
            frames=[
                {
                    "at": "00:01",
                    "highlight": ["Planning", "Prestations en cours"],
                    "crop": [0, 0, 500, 500],
                }
            ]
        )
        frame = res["frames"][0]
        self.assertEqual(frame["encadres"], ["1. Planning", "2. Prestations en cours"])
        img = self.image(res, 1)
        self.assertTrue(all(abs(a - b / 2) <= 3 for a, b in zip(img.size, SCREEN_SIZE)), img.size)
        for label in ("Planning", "Prestations en cours"):
            rect = cap.highlight_box(MENU_BOXES[label], img.size, 1.0)
            cx, cy = cap.badge_center(rect, img.size, cap.BADGE_RADIUS)
            self.assertGreater(
                red_pixels(img, (cx - 10, cy - 10, cx + 10, cy + 10)), 60, label
            )  # pastille numérotée

    def test_at_seul_inchange(self):
        res = self.call(at=["00:01"])
        self.assertEqual(
            self.graph_paths(), [self.base, f"{self.base}/thumbnails", f"{self.base}/content"]
        )
        self.assertEqual(res["images"], ["miniature", "00:01"])
        self.assertEqual(self.image(res, 2).size, (1920, 1080))  # ni détourage ni recadrage
        self.assertEqual(set(res["frames"][0]), {"at", "link", "image"})
        self.assertEqual(res["_images"][1]["audience"], ["user", "assistant"])
        self.assertNotIn("audience", res["_images"][0])
        self.assertEqual(res["how_to_use"], rec.HOW_TO_USE_AT)
        self.assertEqual(red_pixels(self.image(res, 2)), 0)

    def test_trim_explicite_avec_at(self):
        res = self.call(at=["00:01"], trim=True)
        self.assertTrue(res["frames"][0]["detoure"])
        self.assertEqual(self.image(res, 2).size[0], SCREEN_SIZE[0])

    def test_budget_de_lecture_depasse_image_rendue_sans_cadre(self):
        saved = rec.OCR_MIN_SECONDS
        rec.OCR_MIN_SECONDS = 1e6
        try:
            res = self.call(frames=[{"at": "00:01", "highlight": ["Planning"]}])
        finally:
            rec.OCR_MIN_SECONDS = saved
        frame = res["frames"][0]
        self.assertIn("temps dépassé", frame["note"])
        self.assertEqual(frame["image"], 1)
        self.assertEqual(red_pixels(self.image(res, 1)), 0)

    def test_budget_d_appel_depasse_avant_extraction(self):
        saved = rec.CALL_BUDGET_SECONDS
        rec.CALL_BUDGET_SECONDS = 0.0
        try:
            res = self.call(frames=[{"at": "00:01", "highlight": ["Planning"]}])
        finally:
            rec.CALL_BUDGET_SECONDS = saved
        self.assertEqual(res["frames"][0]["error"], "temps dépassé")
        self.assertNotIn("_images", res)

    def test_vingt_etapes_dans_le_budget(self):
        stamps = [f"{i / 5:.1f}" for i in range(20)]  # 20 repères distincts sur 4 s
        started = time.monotonic()
        preview = self.call(at=stamps, preview=True)
        t_preview = time.monotonic() - started
        text = json.dumps({k: v for k, v in preview.items() if k != "_images"}, ensure_ascii=False)
        self.assertLess(len(text), 28_000)
        self.assertEqual(len(preview["_images"]), 20)
        steps = [
            {
                "at": s,
                "highlight": ["Mes indisponibilités" if float(s) < 2 else "Valider la demande"],
            }
            for s in stamps
        ]
        started = time.monotonic()
        final = self.call(frames=steps)
        t_final = time.monotonic() - started
        rec._FRAME_CACHE.clear()
        rec._OCR_CACHE.clear()
        started = time.monotonic()
        cold = self.call(frames=steps)
        t_cold = time.monotonic() - started
        print(
            f"\n[mesure] 20 repères 1080p, {rec.OCR_WORKERS} fils : preview {t_preview:.1f} s, final après "
            f"preview {t_final:.1f} s, final sans preview {t_cold:.1f} s",
            file=sys.stderr,
        )
        for res in (final, cold):
            self.assertEqual(len(res["_images"]), 20)
            self.assertTrue(
                all(f["encadres"] for f in res["frames"]), [f.get("note") for f in res["frames"]]
            )
        self.assertLess(max(t_preview, t_final, t_cold), rec.CALL_BUDGET_SECONDS)

    def test_cache_ne_contourne_pas_le_droit_de_telechargement(self):
        self.call(at=["00:01"], preview=True)
        self.g.on(f"{self.base}/content", lambda r: forbidden())
        res = self.call(frames=[{"at": "00:01", "highlight": ["Planning"]}])
        self.assertNotIn("_images", res)
        self.assertIn("organisateur", " ".join(res["notes"]))

    def test_arguments_invalides(self):
        bad = (
            {"frames": [{"at": "00:01", "crop": [0, 0, 1200, 500]}]},
            {"frames": [{"at": "00:01", "crop": [0, 0, 20, 500]}]},
            {"frames": [{"at": "00:01", "crop": [0, 0, 500]}]},
            {"frames": [{"at": "00:01", "highlight": [f"t{i}" for i in range(6)]}]},
            {"frames": [{"at": "4h40"}]},
        )
        for kw in bad:
            self.assertEqual(self.call(**kw)["error"], "INVALID_ARGUMENTS", kw)
        self.assertEqual(self.g.calls, [])

    def test_schema_sans_reference_et_champs_decrits(self):
        spec = get_registry().get("meetings_get_recording")
        params = spec.parameters
        self.assertNotIn("$ref", json.dumps(params))
        self.assertNotIn("$defs", params)
        props = params["properties"]
        self.assertEqual(set(props["frames"]["items"]["properties"]), {"at", "highlight", "crop"})
        self.assertEqual(props["frames"]["items"]["required"], ["at"])
        for name in ("preview", "frames", "trim"):
            self.assertTrue(props[name]["description"], name)
        self.assertIn("preview: true", spec.description)
        self.assertIn("highlight", spec.description)


if __name__ == "__main__":
    unittest.main()
