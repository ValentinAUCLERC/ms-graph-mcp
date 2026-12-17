"""Tests des outils mail corrigés par Intrabot (intrabot_mail.py), exécutés au build de l'image.

Graph est simulé par un httpx.MockTransport : aucun appel réseau. Le faux Graph
applique la règle qui faisait échouer l'original (400 InefficientFilter quand
$orderby porte sur une propriété absente de $filter), vérifiée le 2026-12-14
sur une vraie boîte.
    python -m unittest discover -s /tmp/tests -v
"""

from __future__ import annotations

import asyncio
import json
import unittest
import urllib.parse

import httpx

import ms_graph_mcp  # noqa: F401  (enregistre les outils)
from ms_graph_mcp import intrabot_mail as m
from ms_graph_mcp.allowlists import READ_TOOL_NAME_SET, resolve_read_tools
from ms_graph_mcp.tooling import get_registry

CONV = "AAQkADJlMjkyOGIwLWRjODctNDVkYi04MTZkLTA0ODI3YjJjMWMzMQAQALdk6GfFkl9NlCF71qk-jQA="
MSG_ID = "AQMkADJlMjkyOGIwLWRjODctNDVkYi04MTZkLTA0ODI3YjJjMWMzMQBGAAADGtgPqA-_T0SoEjKLw40VhwcA0eZYFfjc5kC1X2O0Tt3bNAAAAgEMAAAA=="
CTX = {"access_token": "tok"}


def message(
    i: int,
    *,
    subject: str = "[#RJW-827-72276]: Urgent",
    unique: str | None = None,
    body: str | None = None,
    sender: str = "Olivier Doucet",
    address: str = "odoucet@oxeva.fr",
) -> dict:
    body = (
        body
        if body is not None
        else f"Réponse {i}\r\n\r\n\r\n\r\nLe {i - 1} a écrit :\r\n> message {i - 1}"
    )
    return {
        "id": f"msg-{i}",
        "subject": subject,
        "from": {"emailAddress": {"name": sender, "address": address}},
        "toRecipients": [
            {"emailAddress": {"name": "Valentin AUCLERC", "address": "v.auclerc@intrapole.fr"}}
        ],
        "ccRecipients": [],
        "receivedDateTime": f"2026-01-27T10:{i:02d}:00Z",
        "hasAttachments": False,
        "conversationId": CONV,
        "webLink": f"https://outlook.office365.com/owa/?ItemID=msg-{i}",
        "uniqueBody": {
            "contentType": "text",
            "content": unique if unique is not None else f"Réponse {i}\r\n",
        },
        "body": {"contentType": "text", "content": body},
    }


class FakeGraph:
    """Faux /me/messages : filtre conversationId, tri, pagination par nextLink."""

    def __init__(self, messages: list[dict], page_size: int = 50) -> None:
        self.messages = messages
        self.page_size = page_size
        self.calls: list[httpx.Request] = []
        self.by_id: dict[str, dict] = {}
        # Ids que le filtre conversationId refuse (400) : ids de message, ids abîmés.
        self.refused: set[str] = set()
        self.status: int | None = None

    def handler(self, request: httpx.Request) -> httpx.Response:
        self.calls.append(request)
        if self.status:
            return httpx.Response(
                self.status,
                headers={"Retry-After": "7"},
                json={"error": {"code": "TooManyRequests", "message": "slow down"}},
            )
        raw = request.url.query.decode()
        q = dict(urllib.parse.parse_qsl(raw))
        path = urllib.parse.unquote(request.url.path).removeprefix("/v1.0")
        if path.startswith("/me/messages/"):
            found = self.by_id.get(path.removeprefix("/me/messages/"))
            if not found:
                return httpx.Response(
                    404, json={"error": {"code": "ErrorItemNotFound", "message": "nope"}}
                )
            return httpx.Response(200, json={"conversationId": found["conversationId"]})
        flt, order = q.get("$filter", ""), q.get("$orderby", "")
        if order and order.split()[0] not in flt:
            return httpx.Response(
                400,
                json={
                    "error": {
                        "code": "InefficientFilter",
                        "message": "The restriction or sort order is too complex for this operation.",
                    }
                },
            )
        items = self.messages
        if "conversationId eq '" in flt:
            wanted = flt.split("conversationId eq '", 1)[1].rsplit("'", 1)[0].replace("''", "'")
            if wanted in self.by_id or wanted in self.refused:
                # Vrai Graph (2026-12-14) : un id de message dans ce filtre → 400, pas une liste vide.
                return httpx.Response(
                    400,
                    json={
                        "error": {
                            "code": "ErrorInvalidValueForFilter",
                            "message": "The value in the filter is invalid.",
                        }
                    },
                )
            items = [x for x in items if x["conversationId"] == wanted]
        if "flag/flagStatus eq 'flagged'" in flt:
            items = [x for x in items if (x.get("flag") or {}).get("flagStatus") == "flagged"]
        items = sorted(items, key=lambda x: x["receivedDateTime"], reverse=order.endswith("desc"))
        skip = int(q.get("$skip", "0"))
        top = int(q.get("$top", str(self.page_size)))
        size = min(top, self.page_size)
        chunk = items[skip : skip + size]
        out: dict = {"value": chunk}
        if skip + size < len(items):
            nq = dict(q, **{"$skip": str(skip + size)})
            out["@odata.nextLink"] = (
                f"https://graph.microsoft.com/v1.0/me/messages?{m.odata_query(nq)}"
            )
        return httpx.Response(200, json=out)

    def install(self) -> None:
        transport = httpx.MockTransport(self.handler)
        m._client = lambda **kw: httpx.AsyncClient(transport=transport, **kw)


def run(coro):
    return asyncio.run(coro)


def thread(conversation_id: str = CONV, **kw) -> dict:
    return run(m.mail_get_thread(m.GetEmailThreadInput(conversation_id=conversation_id, **kw), CTX))


class HelpersTest(unittest.TestCase):
    def test_clean_text_compacts_lines_and_drops_first_contact_banner(self) -> None:
        raw = (
            "Vous n’obtenez pas souvent d’e-mail à partir de jsenzier@oxeva.fr. Pourquoi c’est important\r\n\r\n"
            "Bonjour Guillaume,  \r\n\r\n\r\n\r\nNous revenons vers toi.\r\n"
        )
        self.assertEqual(m.clean_text(raw), "Bonjour Guillaume,\n\nNous revenons vers toi.")

    def test_clean_text_drops_signature_image_placeholders(self) -> None:
        raw = "Bien cordialement,\r\n\r\n[cid:d4c75b34-5d2a-4c8f-9f00-3b1f0c0e8a11]\r\n\r\nValentin AUCLERC"
        self.assertEqual(m.clean_text(raw), "Bien cordialement,\n\nValentin AUCLERC")

    def test_clean_text_unwraps_safelinks_and_doubled_links(self) -> None:
        # Extrait réel (2026-08-28, Oxeva) : chaque lien coûte ~400 caractères emballé par Defender.
        safe = (
            "<https://fra01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fapp.eventsoft.fr%2Fstatic"
            "%2Fjs%2Fmain.xxx.js%3Ftestrandom%3D146&data=05%7C02%7Cv.auclerc%40intrapole.fr%7C3284cc9f&"
            "sdata=T3%2B3hNTeKK3Lo22Rw03pzyzsFaC8reE9EVUcVNbQpU8%3D&reserved=0>"
        )
        raw = (
            f"https://app.eventsoft.fr/static/js/main.xxx.js?testrandom=146{safe} => 404\r\n"
            "Email: support@oxeva.fr<mailto:support@oxeva.fr>\r\n"
            "intrapole.fr<https://www.intrapole.fr/?utm_campaign=Signature>"
        )
        self.assertEqual(
            m.clean_text(raw),
            "https://app.eventsoft.fr/static/js/main.xxx.js?testrandom=146 => 404\n"
            "Email: support@oxeva.fr\n"
            "intrapole.fr<https://www.intrapole.fr/?utm_campaign=Signature>",
        )

    def test_clean_text_stays_fast_on_huge_unbroken_text(self) -> None:
        import time

        started = time.monotonic()
        m.clean_text("A" * 300_000 + "<B>")
        self.assertLess(time.monotonic() - started, 2.0)

    def test_odata_query_keeps_dollar_and_quotes_and_encodes_spaces(self) -> None:
        qs = m.odata_query({"$filter": f"conversationId eq '{CONV}'", "$top": 50})
        self.assertTrue(qs.startswith("$filter=conversationId%20eq%20'AAQk"))
        self.assertNotIn("+", qs)
        self.assertIn("%3D'", qs)  # le « = » final de l'id est encodé, pas pris pour un séparateur
        self.assertTrue(qs.endswith("&$top=50"))

    def test_refuses_urls_outside_graph(self) -> None:
        with self.assertRaises(ValueError):
            run(m._get("tok", "https://evil.example/v1.0/me/messages"))


class MailGetThreadTest(unittest.TestCase):
    def test_original_query_shape_is_what_graph_refuses(self) -> None:
        # Garde-fou du faux Graph : la requête de ms_graph_mcp 0.3.0 doit y échouer comme en vrai.
        g = FakeGraph([message(1)])
        g.install()
        with self.assertRaises(m.GraphError) as ctx:
            run(
                m._get(
                    "tok",
                    "/me/messages",
                    params={
                        "$filter": f"conversationId eq '{CONV}'",
                        "$orderby": "receivedDateTime asc",
                    },
                )
            )
        self.assertEqual((ctx.exception.status, ctx.exception.code), (400, "InefficientFilter"))

    def test_reads_whole_thread_oldest_first_in_plain_text(self) -> None:
        msgs = [message(3), message(1, unique="", body="Premier message\r\n"), message(2)]
        msgs.append(dict(message(9), conversationId="autre-fil"))
        g = FakeGraph(msgs)
        g.install()
        res = thread()
        self.assertNotIn("error", res)
        self.assertEqual(res["message_count"], 3)
        self.assertEqual([x["id"] for x in res["messages"]], ["msg-1", "msg-2", "msg-3"])
        self.assertEqual([x["index"] for x in res["messages"]], [0, 1, 2])
        # uniqueBody : la partie nouvelle, sans le fil cité ; repli sur body s'il est vide.
        self.assertEqual(res["messages"][0]["body_text"], "Premier message")
        self.assertEqual(res["messages"][1]["body_text"], "Réponse 2")
        self.assertEqual(res["messages"][1]["to"], ["Valentin AUCLERC <v.auclerc@intrapole.fr>"])
        self.assertTrue(res["complete"])
        self.assertIsNone(res["next_offset"])
        self.assertEqual(res["web_link"], "https://outlook.office365.com/owa/?ItemID=msg-3")
        req = g.calls[0]
        self.assertEqual(req.headers["Prefer"], 'outlook.body-content-type="text"')
        q = dict(urllib.parse.parse_qsl(req.url.query.decode()))
        self.assertEqual(q["$orderby"], "receivedDateTime asc")
        self.assertTrue(
            q["$filter"].startswith(
                "receivedDateTime ge 1900-01-01T00:00:00Z and conversationId eq"
            )
        )
        self.assertIn("uniqueBody", q["$select"])

    def test_forward_keeps_full_body(self) -> None:
        fwd = message(
            1,
            subject="TR: [oxeva/intrapole] Run failed",
            unique="Vous pouvez regarder ?",
            body="Vous pouvez regarder ?\r\n\r\nDe : GitHub\r\nERROR: failed to solve",
        )
        FakeGraph([fwd]).install()
        res = thread()
        self.assertIn("ERROR: failed to solve", res["messages"][0]["body_text"])

    def test_long_thread_is_paged_under_the_intrabot_limit(self) -> None:
        msgs = [message(i, unique=("ligne de texte " * 200) + f"fin {i}") for i in range(1, 31)]
        g = FakeGraph(msgs, page_size=10)  # oblige à suivre les nextLink
        g.install()
        seen: list[str] = []
        offset, pages = 0, 0
        while offset is not None:
            res = thread(offset=offset, max_results=50)
            pages += 1
            self.assertLess(len(json.dumps(res, ensure_ascii=False)), 28_000)
            self.assertEqual(res["message_count"], 30)
            seen += [x["id"] for x in res["messages"]]
            offset = res["next_offset"]
            if offset is not None:
                self.assertIn(f"offset={offset}", res["next_step"])
        self.assertGreater(pages, 1)
        self.assertEqual(seen, [f"msg-{i}" for i in range(1, 31)])
        for call in g.calls:
            self.assertEqual(call.headers["Prefer"], 'outlook.body-content-type="text"')

    def test_huge_message_is_cut_and_flagged(self) -> None:
        FakeGraph([message(1, unique="x" * 20_000)]).install()
        msg = thread()["messages"][0]
        self.assertTrue(msg["body_truncated"])
        self.assertLessEqual(len(msg["body_text"]), m.MESSAGE_MAX_CHARS + 4)

    def test_message_id_instead_of_conversation_id_still_works(self) -> None:
        g = FakeGraph([message(1), message(2)])
        g.by_id[MSG_ID] = {"conversationId": CONV}
        g.install()
        res = thread(MSG_ID)
        self.assertEqual(res["conversation_id"], CONV)
        self.assertEqual(res["message_count"], 2)

    def test_unknown_conversation_is_not_found(self) -> None:
        FakeGraph([message(1)]).install()
        res = thread("AAQkInconnu=")
        self.assertEqual(res["error"], "NOT_FOUND")

    def test_id_refused_by_graph_and_unknown_as_message_reports_the_error(self) -> None:
        g = FakeGraph([message(1)])
        g.refused.add("AQMkSupprime==")  # ni fil, ni message (supprimé, ou id tronqué)
        g.install()
        res = thread("AQMkSupprime==")
        self.assertEqual((res["error"], res["status_code"]), ("UPSTREAM_ERROR", 400))
        self.assertIn("ErrorInvalidValueForFilter", res["message"])

    def test_offset_past_the_end_is_refused(self) -> None:
        FakeGraph([message(1)]).install()
        self.assertEqual(thread(offset=5)["error"], "INVALID_ARGUMENTS")

    def test_throttling_is_reported(self) -> None:
        g = FakeGraph([message(1)])
        g.status = 429
        g.install()
        self.assertEqual(thread()["error"], "THROTTLED")


class MailListFlaggedTest(unittest.TestCase):
    def test_lists_flagged_newest_first(self) -> None:
        a, b, c = message(1), message(2), message(3)
        a["flag"] = {"flagStatus": "flagged"}
        c["flag"] = {"flagStatus": "flagged"}
        g = FakeGraph([a, b, c])
        g.install()
        res = run(m.mail_list_flagged(m.GetFlaggedEmailsInput(max_results=10), CTX))
        self.assertEqual([x["id"] for x in res], ["msg-3", "msg-1"])
        self.assertTrue(all(x["flagged"] for x in res))
        q = dict(urllib.parse.parse_qsl(g.calls[0].url.query.decode()))
        self.assertEqual(q["$orderby"], "receivedDateTime desc")


class RegistryTest(unittest.TestCase):
    def test_tools_replaced_and_exposed(self) -> None:
        reg = get_registry()
        for name in (
            "mail_get_thread",
            "get_email_thread",
            "mail_list_flagged",
            "get_flagged_emails",
        ):
            self.assertEqual(reg.get(name).fn.__module__, "ms_graph_mcp.intrabot_mail")
        names = {s.name for s in resolve_read_tools()}
        self.assertTrue({"mail_get_thread", "mail_list_flagged"} <= names)
        self.assertIn("mail_get_thread", READ_TOOL_NAME_SET)


if __name__ == "__main__":
    unittest.main()
