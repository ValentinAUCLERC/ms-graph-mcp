"""Tests des outils réunions Teams d'Intrabot, exécutés au build de l'image (stdlib + httpx).

Graph est simulé par un httpx.MockTransport : aucun appel réseau.
    python -m unittest discover -s /tmp/tests -v
"""

from __future__ import annotations

import asyncio
import json
import unittest
import urllib.parse

import httpx

import ms_graph_mcp  # noqa: F401  (enregistre les outils)
from ms_graph_mcp import intrabot_meetings as m
from ms_graph_mcp.allowlists import READ_TOOL_NAME_SET, resolve_read_tools
from ms_graph_mcp.tooling import get_registry

TENANT = "478ef4d0-191e-47ae-b42b-7fe2dfc65230"
ORGANIZER_OID = "1c9165ff-ae92-49af-89b4-415554a36a51"
THREAD = "19:meeting_OTBlOTcxMzAtNzc0YS00YzA1LThiZWEtZThkM2Y4ZDJhYTA1@thread.v2"
# Id documenté par Microsoft pour ce fil et cet organisateur (exemple getAllTranscripts).
MEETING_ID = (
    "MSoxYzkxNjVmZi1hZTkyLTQ5YWYtODliNC00MTU1NTRhMzZhNTEqMCoqMTk6bWVldGluZ19PVEJsT1RjeE16QXRO"
    "emMwWVMwMFl6QTFMVGhpWldFdFpUaGtNMlk0WkRKaFlUQTFAdGhyZWFkLnYy"
)


def join_url(thread: str = THREAD, oid: str = ORGANIZER_OID) -> str:
    context = urllib.parse.quote(json.dumps({"Tid": TENANT, "Oid": oid}, separators=(",", ":")))
    return f"https://teams.microsoft.com/l/meetup-join/{urllib.parse.quote(thread, safe='')}/0?context={context}"


def recap_url(thread: str = THREAD, oid: str = ORGANIZER_OID, **extra: str) -> str:
    """Lien « récap » Teams d'une réunion planifiée (même encodage que Teams)."""
    params = {
        "driveId": "b!abc",
        "driveItemId": "01ITEM",
        "sitePath": "https://intrapolefr-my.sharepoint.com/personal/v_auclerc_intrapole_fr",
        "fileUrl": "https://intrapolefr-my.sharepoint.com/personal/v_auclerc_intrapole_fr/Documents/"
        "Enregistrements/Présentation Youtrack.mp4?web=1",
        "iCalUid": "040000008200E00074C5B7101A82E00800000000",
        "threadId": thread,
        "organizerId": oid,
        "tenantId": TENANT,
        "callId": "11a9791b-cda0-49cf-865f-d8a59bfcdfbc",
        "threadType": "Meeting",
        "meetingType": "Scheduled",
        "subType": "RecapSharingLink_RecapCore",
        "recapType": "RecordingAndTranscript",
        **extra,
    }
    return "https://teams.microsoft.com/l/meetingrecap?" + urllib.parse.urlencode(params)


# Lien réel (conversation prod du 14/12/2026) : appel improvisé dans un chat de groupe.
RECAP_GROUP_CHAT = (
    "https://teams.microsoft.com/l/meetingrecap?driveId=b%21DC-1f36sgkqCJ8flxMGFCjKxTber-6RFoWdtfF9ddXtF0"
    "MeK4C63Qpx-rilXWlB1&driveItemId=01GUTYYWHMP64HPDJHRNBKZ7CZAJXXC43T&sitePath=https%3A%2F%2Fintrapolefr"
    "-my.sharepoint.com%2Fpersonal%2Fm_belair_intrapole_fr&fileUrl=https%3A%2F%2Fintrapolefr-my.sharepoint"
    ".com%2Fpersonal%2Fm_belair_intrapole_fr%2FDocuments%2FEnregistrements%2FInstallation+Client+PGS-HOST"
    ".mp4%3Fweb%3D1&iCalUid=mis&threadId=19%3A33c36ed5ed924cf7bae61b7b9de08e37%40thread.v2&organizerId="
    "8b358935-376b-42c2-a5c7-13d8f666e987&tenantId=478ef4d0-191e-47ae-b42b-7fe2dfc65230&callId=11a9791b-"
    "cda0-49cf-865f-d8a59bfcdfbc&threadType=GroupChat&meetingType=Unknown&subType=RecapSharingLink_"
    "RecapCore&recapType=RecordingAndTranscript"
)


def event(id_: str, subject: str, start: str, end: str, url: str | None) -> dict:
    out = {
        "id": id_,
        "subject": subject,
        "start": {"dateTime": start, "timeZone": "UTC"},
        "end": {"dateTime": end, "timeZone": "UTC"},
        "organizer": {
            "emailAddress": {"name": "Valentin AUCLERC", "address": "v.auclerc@intrapole.fr"}
        },
        "attendees": [
            {"emailAddress": {"name": "Hatem HELLAL", "address": "h.hellal@intrapole.fr"}},
            {
                "emailAddress": {
                    "name": "Pascal Tursan d'Espaignet",
                    "address": "p.tursan@intrapole.fr",
                }
            },
        ],
        "isOnlineMeeting": url is not None,
        "onlineMeeting": {"joinUrl": url} if url else None,
    }
    return out


VTT = """WEBVTT

0f7d1c5e-1b2a-4f0e-9d7e-3c2b1a0f9e8d/12-0
00:00:03.120 --> 00:00:05.480
<v Valentin AUCLERC>Bonjour à tous, on regarde YouTrack Helpdesk.</v>

0f7d1c5e-1b2a-4f0e-9d7e-3c2b1a0f9e8d/13-0
00:00:05.500 --> 00:00:08.000
<v Valentin AUCLERC>C&apos;est la comparaison avec Freshdesk.</v>

00:00:09.000 --> 00:00:12.000
<v Hatem HELLAL>Et pour les tickets fermés ?</v>

00:04:40.000 --> 00:04:44.000
<v Hatem HELLAL>On a besoin d'une fiche client.</v>

00:04:45.000 --> 00:04:49.000
<v Pascal Tursan d'Espaignet>D'accord avec Hatem.</v>
"""


class FakeGraph:
    def __init__(self) -> None:
        self.routes: dict[tuple[str, str], object] = {}
        self.calls: list[httpx.Request] = []

    def on(self, path: str, response: object) -> None:
        self.routes[("GET", path)] = response

    def count(self, path: str) -> int:
        return sum(1 for r in self.calls if self._path(r) == path)

    @staticmethod
    def _path(request: httpx.Request) -> str:
        return urllib.parse.unquote(request.url.path).removeprefix("/v1.0")

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.calls.append(request)
        resp = self.routes.get((request.method, self._path(request)))
        if resp is None:
            return httpx.Response(404, json={"error": {"code": "NotFound", "message": "nope"}})
        if callable(resp):
            resp = resp(request)
        if isinstance(resp, httpx.Response):
            return resp
        if isinstance(resp, str):
            return httpx.Response(200, text=resp)
        return httpx.Response(200, json=resp)

    def install(self) -> None:
        transport = httpx.MockTransport(self.handler)
        m._client = lambda **kw: httpx.AsyncClient(transport=transport, **kw)


def forbidden(inner: str = "", message: str = "Forbidden") -> httpx.Response:
    err: dict = {"code": "Forbidden", "message": message}
    if inner:
        err["innerError"] = {"code": inner}
    return httpx.Response(403, json={"error": err})


def run(coro):
    return asyncio.run(coro)


CTX = {"access_token": "tok"}
TRANSCRIPTS = f"/me/onlineMeetings/{MEETING_ID}/transcripts"


class PureHelpersTest(unittest.TestCase):
    def test_meeting_id_from_join_url_matches_graph_format(self):
        self.assertEqual(m.online_meeting_id_from_join_url(join_url()), MEETING_ID)

    def test_meeting_id_from_scheduled_meeting_recap(self):
        self.assertEqual(m.online_meeting_id_from_join_url(recap_url()), MEETING_ID)

    def test_adhoc_call_recap_gives_no_id(self):
        self.assertIsNone(m.online_meeting_id_from_join_url(RECAP_GROUP_CHAT))
        self.assertIsNone(m.online_meeting_id_from_join_url(recap_url(oid="pas-un-oid")))
        recap = m.parse_recap_url(RECAP_GROUP_CHAT)
        self.assertEqual(recap["threadId"], "19:33c36ed5ed924cf7bae61b7b9de08e37@thread.v2")
        self.assertEqual(recap["threadType"], "GroupChat")

    def test_short_or_foreign_links_give_none(self):
        self.assertIsNone(
            m.online_meeting_id_from_join_url("https://teams.microsoft.com/meet/123456?p=abc")
        )
        self.assertIsNone(
            m.online_meeting_id_from_join_url("https://example.com/l/meetup-join/x/0")
        )
        self.assertIsNone(m.online_meeting_id_from_join_url(join_url(oid="pas-un-oid")))

    def test_parse_vtt_merges_turns_and_cleans(self):
        lines = m.compact_turns(m.parse_vtt(VTT))
        self.assertEqual(
            lines,
            [
                "[00:03] Valentin AUCLERC : Bonjour à tous, on regarde YouTrack Helpdesk. "
                "C'est la comparaison avec Freshdesk.",
                "[00:09] Hatem HELLAL : Et pour les tickets fermés ?",
                "[04:40] Hatem HELLAL : On a besoin d'une fiche client.",
                "[04:45] Pascal Tursan d'Espaignet : D'accord avec Hatem.",
            ],
        )

    def test_hour_timestamps_and_speaker_shares(self):
        cues = m.parse_vtt(
            "WEBVTT\n\n01:02:03.000 --> 01:02:05.000\n<v A>aaaa</v>\n\n"
            "01:02:06.000 --> 01:02:07.000\n<v B>b</v>\n"
        )
        self.assertEqual(m.compact_turns(cues)[0], "[1:02:03] A : aaaa")
        shares = m.speaker_shares(cues, buckets=4)
        self.assertEqual([(x["name"], x["share"]) for x in shares], [("A", "80 %"), ("B", "20 %")])
        # horizon 3727 s, 4 cases de ~932 s : tout se passe dans la dernière.
        self.assertEqual(shares[0]["activity"], "0001")

    def test_activity_timeline(self):
        cues = [m.Cue(0, "A", "x", 30), m.Cue(30, "B", "y", 40), m.Cue(40, "A", "z", 60)]
        shares = {x["name"]: x["activity"] for x in m.speaker_shares(cues, buckets=6)}
        self.assertEqual(shares, {"A": "333033", "B": "000300"})

    def test_unknown_format_keeps_text(self):
        cues = m.parse_vtt("Bonjour.\nSuite du texte.")
        self.assertEqual([c.text for c in cues], ["Bonjour.", "Suite du texte."])

    def test_page_cuts_on_lines_without_loss(self):
        text = "\n".join(f"[00:{i:02d}] X : " + "mot " * 30 for i in range(60))
        out, offset = [], 0
        while offset is not None:
            chunk, offset = m.page(text, offset, size=500)
            self.assertLessEqual(len(chunk), 500)
            out.append(chunk)
        self.assertEqual("\n".join(out), text)

    def test_get_refuses_non_graph_url(self):
        with self.assertRaises(ValueError):
            run(m._get("tok", "https://evil.example/v1.0/me"))


class ListMeetingsTest(unittest.TestCase):
    def setUp(self):
        self.g = FakeGraph()
        self.g.install()
        url = join_url()
        self.g.on(
            "/me/calendarView",
            {
                "value": [
                    event(
                        "EV3",
                        "Point hebdo YouTrack",
                        "2026-11-17T13:00:00.0000000",
                        "2026-11-17T14:00:00.0000000",
                        url,
                    ),
                    event(
                        "EV2",
                        "Déjeuner",
                        "2026-11-12T11:00:00.0000000",
                        "2026-11-12T12:00:00.0000000",
                        None,
                    ),
                    event(
                        "EV1",
                        "Point hebdo YouTrack",
                        "2026-11-10T13:00:00.0000000",
                        "2026-11-10T14:00:00.0000000",
                        url,
                    ),
                ]
            },
        )

    def test_lists_teams_meetings_with_transcript_per_occurrence(self):
        self.g.on(
            TRANSCRIPTS, {"value": [{"id": "T1", "createdDateTime": "2026-11-10T13:01:12.123Z"}]}
        )
        res = run(
            m.meetings_list_with_transcripts(m.ListMeetingsInput(subject_contains="youtrack"), CTX)
        )
        rows = res["meetings"]
        self.assertEqual([r["event_id"] for r in rows], ["EV3", "EV1"])
        self.assertEqual(rows[0]["transcript"], "aucune")
        self.assertEqual(rows[1]["transcript"], "disponible")
        self.assertEqual(rows[1]["start"], "2026-11-10 14:00")  # heure de Paris
        self.assertEqual(rows[1]["end"], "15:00")
        self.assertEqual(self.g.count(TRANSCRIPTS), 1)  # récurrente : une seule lecture

    def test_subject_filter_ignores_accents(self):
        self.g.on(TRANSCRIPTS, {"value": []})
        res = run(
            m.meetings_list_with_transcripts(
                m.ListMeetingsInput(subject_contains="HEBDO youtrack"), CTX
            )
        )
        self.assertEqual(res["returned"], 2)
        res = run(
            m.meetings_list_with_transcripts(m.ListMeetingsInput(subject_contains="déjeuner"), CTX)
        )
        self.assertEqual(res["returned"], 0)  # pas une réunion Teams
        self.assertIn("hint", res)

    def test_all_denied_gives_a_warning(self):
        self.g.on(TRANSCRIPTS, lambda r: forbidden(message="Insufficient privileges"))
        res = run(m.meetings_list_with_transcripts(m.ListMeetingsInput(), CTX))
        self.assertTrue(all(r["transcript"] == "inconnu (ACCESS_DENIED)" for r in res["meetings"]))
        self.assertIn("OnlineMeetingTranscript.Read.All", res["warning"])
        self.assertIn("Insufficient privileges", res["graph_error"])

    def test_future_meeting_is_not_looked_up(self):
        self.g.on(
            "/me/calendarView",
            {
                "value": [
                    event(
                        "EV9",
                        "Point hebdo YouTrack",
                        "2099-01-05T13:00:00.0000000",
                        "2099-01-05T14:00:00.0000000",
                        join_url(),
                    ),
                ]
            },
        )
        res = run(m.meetings_list_with_transcripts(m.ListMeetingsInput(), CTX))
        self.assertEqual(res["meetings"][0]["transcript"], "à venir")
        self.assertEqual(self.g.count(TRANSCRIPTS), 0)

    def test_bad_dates(self):
        res = run(
            m.meetings_list_with_transcripts(m.ListMeetingsInput(start_date="10/11/2026"), CTX)
        )
        self.assertEqual(res["error"], "INVALID_ARGUMENTS")


class GetTranscriptTest(unittest.TestCase):
    def setUp(self):
        self.g = FakeGraph()
        self.g.install()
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
        self.g.on(
            TRANSCRIPTS,
            {
                "value": [
                    {"id": "T0", "createdDateTime": "2026-11-03T13:00:00Z"},
                    {"id": "T1", "createdDateTime": "2026-11-10T13:01:12.123Z"},
                ]
            },
        )

    def test_reads_the_occurrence_transcript_compacted(self):
        self.g.on(f"{TRANSCRIPTS}/T1/content", VTT)
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV1="), CTX))
        self.assertEqual(res["subject"], "Présentation Youtrack")
        self.assertEqual(res["date"], "2026-11-10 14:00–15:00")
        self.assertEqual(res["transcription_started"], "2026-11-10 14:01")
        self.assertEqual(res["duration"], "04:49")
        self.assertEqual(len(res["speakers"][0]["activity"]), m.TIMELINE_BUCKETS)
        self.assertTrue(res["complete"])
        self.assertIsNone(res["next_offset"])
        self.assertTrue(res["transcript"].startswith("[00:03] Valentin AUCLERC : Bonjour"))
        self.assertEqual(res["speakers"][0]["name"], "Valentin AUCLERC")
        content_call = next(r for r in self.g.calls if r.url.path.endswith("/content"))
        self.assertEqual(content_call.headers["accept"], "text/vtt")
        self.assertEqual(self.g.count(f"{TRANSCRIPTS}/T0/content"), 0)

    def test_long_transcript_is_paged(self):
        cues = "\n\n".join(
            f"00:{i // 60:02d}:{i % 60:02d}.000 --> 00:{i // 60:02d}:{i % 60:02d}.900\n"
            f"<v {'A' if i % 2 else 'B'}>" + "phrase assez longue " * 20 + "</v>"
            for i in range(600)
        )
        self.g.on(f"{TRANSCRIPTS}/T1/content", "WEBVTT\n\n" + cues)
        pages, offset = [], 0
        while True:
            res = run(
                m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV1=", offset=offset), CTX)
            )
            self.assertLessEqual(len(json.dumps(res, ensure_ascii=False)), 28_000)
            pages.append(res["transcript"])
            self.assertEqual(offset == 0, "activity" in res["speakers"][0])
            if res["complete"]:
                break
            self.assertIn(f"offset={res['next_offset']}", res["next_step"])
            offset = res["next_offset"]
        self.assertGreater(len(pages), 1)
        self.assertEqual(len("\n".join(pages)), res["total_chars"])

    def test_speaker_attribution_disabled_falls_back(self):
        def content(request: httpx.Request):
            if request.headers["accept"] == "text/vtt":
                return forbidden("SpeakerAttributionNotAllowed")
            return "WEBVTT\n\n00:00:01.000 --> 00:00:02.000\nBonjour.\n"

        self.g.on(f"{TRANSCRIPTS}/T1/content", content)
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV1="), CTX))
        self.assertEqual(res["transcript"], "[00:01] Bonjour.")
        self.assertIn("ne pas deviner", res["note_speakers"])

    def test_tenant_switch_off_is_explained(self):
        self.g.on(TRANSCRIPTS, lambda r: forbidden("GraphAccessToTranscriptsDisabled"))
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV1="), CTX))
        self.assertEqual(res["error"], "TRANSCRIPT_API_DISABLED")
        self.assertIn("Teams Admin Center", res["message"])
        self.assertEqual(res["subject"], "Présentation Youtrack")

    def test_no_transcript_for_this_occurrence(self):
        self.g.on(TRANSCRIPTS, {"value": [{"id": "T0", "createdDateTime": "2026-11-03T13:00:00Z"}]})
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV1="), CTX))
        self.assertEqual(res["error"], "NO_TRANSCRIPT")
        self.assertEqual(res["other_occurrences_with_transcript"], ["2026-11-03 14:00"])

    def test_derived_id_unknown_falls_back_to_join_url_filter(self):
        self.g.routes.pop(("GET", TRANSCRIPTS))
        self.g.on("/me/onlineMeetings", {"value": [{"id": "OTHER"}]})
        self.g.on(
            "/me/onlineMeetings/OTHER/transcripts",
            {"value": [{"id": "T9", "createdDateTime": "2026-11-10T13:00:30Z"}]},
        )
        self.g.on("/me/onlineMeetings/OTHER/transcripts/T9/content", VTT)
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV1="), CTX))
        self.assertTrue(res["complete"])
        filt = next(
            r
            for r in self.g.calls
            if urllib.parse.unquote(r.url.path).endswith("/me/onlineMeetings")
        )
        self.assertIn("JoinWebUrl eq", urllib.parse.unquote(str(filt.url)))

    def test_join_url_without_event(self):
        self.g.on(
            f"/me/onlineMeetings/{MEETING_ID}",
            {"subject": "Présentation Youtrack", "startDateTime": "2026-11-10T13:00:00Z"},
        )
        self.g.on(f"{TRANSCRIPTS}/T1/content", VTT)
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(join_url=join_url()), CTX))
        self.assertEqual(res["subject"], "Présentation Youtrack")
        self.assertIn("Freshdesk", res["transcript"])  # la plus récente : T1

    def test_requires_an_input(self):
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(), CTX))
        self.assertEqual(res["error"], "INVALID_ARGUMENTS")

    def test_scheduled_meeting_recap_reads_the_transcript(self):
        self.g.on(
            f"/me/onlineMeetings/{MEETING_ID}",
            {"subject": "Présentation Youtrack", "startDateTime": "2026-11-10T13:00:00Z"},
        )
        self.g.on(f"{TRANSCRIPTS}/T1/content", VTT)
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(join_url=recap_url()), CTX))
        self.assertEqual(res["subject"], "Présentation Youtrack")
        self.assertIn("Freshdesk", res["transcript"])
        self.assertEqual(
            self.g.count("/me/onlineMeetings"), 0
        )  # id calculé, pas de filtre JoinWebUrl

    def test_adhoc_call_recap_is_explained_without_calling_graph(self):
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(join_url=RECAP_GROUP_CHAT), CTX))
        self.assertEqual(self.g.calls, [])
        self.assertEqual(res["error"], "ADHOC_CALL_TRANSCRIPT_UNAVAILABLE")
        self.assertFalse(res["retryable"])
        # D'abord l'outil natif stream_transcript (s'il est proposé), la vidéo par fichier, sinon le
        # fichier de transcription téléchargé.
        self.assertTrue(
            res["message"].startswith(
                "Si l'outil stream_transcript est disponible, appelle-le avec "
                "drive_id=b!DC-1f36sgkqCJ8flxMGFCjKxTber-6RFoWdtfF9ddXtF0MeK4C63Qpx-rilXWlB1 "
                "et item_id=01GUTYYWHMP64HPDJHRNBKZ7CZAJXXC43T ; la vidéo et ses vignettes : "
                "meetings_get_recording avec les mêmes drive_id et item_id. Sinon demande à l'utilisateur"
            )
        )
        for words in (
            "appel Teams improvisé",
            "conversation de groupe",
            "droits délégués",
            "Transcription › Télécharger",
            "la joindre à la conversation",
        ):
            self.assertIn(words, res["message"])
        self.assertEqual(res["recording"], "Installation Client PGS-HOST.mp4")
        self.assertEqual(
            res["recording_url"],
            "https://intrapolefr-my.sharepoint.com/personal/m_belair_intrapole_fr/Documents/"
            "Enregistrements/Installation%20Client%20PGS-HOST.mp4?web=1",
        )
        self.assertEqual(
            res["drive_id"], "b!DC-1f36sgkqCJ8flxMGFCjKxTber-6RFoWdtfF9ddXtF0MeK4C63Qpx-rilXWlB1"
        )
        self.assertEqual(res["item_id"], "01GUTYYWHMP64HPDJHRNBKZ7CZAJXXC43T")
        self.assertEqual(res["chat_id"], "19:33c36ed5ed924cf7bae61b7b9de08e37@thread.v2")

    def test_recap_of_unknown_meeting_never_reaches_the_join_url_filter(self):
        self.g.routes.pop(("GET", TRANSCRIPTS))
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(join_url=recap_url()), CTX))
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertEqual(self.g.count("/me/onlineMeetings"), 0)

    def test_unknown_link_is_refused_before_graph(self):
        url = "https://intrapolefr-my.sharepoint.com/personal/x/_layouts/15/stream.aspx?id=%2Fpersonal%2Fx"
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(join_url=url), CTX))
        self.assertEqual(res["error"], "INVALID_ARGUMENTS")
        self.assertIn("event_id", res["message"])
        self.assertEqual(self.g.calls, [])

    def test_short_link_still_uses_the_join_url_filter(self):
        self.g.on("/me/onlineMeetings", {"value": [{"id": MEETING_ID}]})
        self.g.on(f"/me/onlineMeetings/{MEETING_ID}", {"subject": "Présentation Youtrack"})
        self.g.on(f"{TRANSCRIPTS}/T1/content", VTT)
        url = "https://teams.microsoft.com/meet/123456789?p=abcdef"
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(join_url=url), CTX))
        self.assertTrue(res["complete"])
        self.assertEqual(self.g.count("/me/onlineMeetings"), 1)

    def test_event_with_a_non_teams_link_skips_the_join_url_filter(self):
        self.g.on(
            "/me/events/EV7",
            event(
                "EV7",
                "Zoom client",
                "2026-11-10T13:00:00.0000000",
                "2026-11-10T14:00:00.0000000",
                "https://zoom.us/j/123",
            ),
        )
        res = run(m.meetings_get_transcript(m.GetTranscriptInput(event_id="EV7"), CTX))
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertEqual(self.g.count("/me/onlineMeetings"), 0)


class RegistryTest(unittest.TestCase):
    def test_tools_replaced_and_plumbing_hidden(self):
        reg = get_registry()
        for name in ("meetings_list_with_transcripts", "meetings_get_transcript"):
            self.assertEqual(reg.get(name).fn.__module__, "ms_graph_mcp.intrabot_meetings")
            self.assertIn(name, READ_TOOL_NAME_SET)
        for hidden in (
            "meetings_get_from_join_url",
            "meetings_list_transcripts",
            "meetings_get_transcript_by_event",
        ):
            self.assertNotIn(hidden, READ_TOOL_NAME_SET)
        self.assertEqual(
            reg.get("get_meeting_transcript").fn.__module__, "ms_graph_mcp.intrabot_meetings"
        )
        names = [s.name for s in resolve_read_tools()]
        self.assertIn("meetings_get_transcript", names)


if __name__ == "__main__":
    unittest.main()
