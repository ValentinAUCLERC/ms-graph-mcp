"""Tests du correctif des ids de chat Teams (patch-chat-ids.py), exécutés au build de l'image.

Graph est simulé en remplaçant graph_get / graph_post du module chats : aucun appel réseau.
    python -m unittest discover -s /tmp/tests -v
"""

from __future__ import annotations

import asyncio
import unittest
import urllib.parse
from unittest import mock

import ms_graph_mcp  # noqa: F401  (enregistre les outils)
from ms_graph_mcp import chats
from ms_graph_mcp.odata import validate_chat_id, validate_graph_id

# Ids réels renvoyés par chat_list (groupe, 1:1, réunion) + conversation avec soi-même.
GROUP = "19:ea3c9da0b6a444e2aded10462f18951d@thread.v2"
ONE_ON_ONE = (
    "19:3616fcb7-2624-4fbc-9d33-697b4fad286e_6a24e249-e97c-4026-9e54-32efe7eaac06@unq.gbl.spaces"
)
MEETING = "19:meeting_OTBlOTcxMzAtNzc0YS00YzA1LThiZWEtZThkM2Y4ZDJhYTA1@thread.v2"
SELF = "48:notes"
CONTEXT = {"access_token": "token"}


class ValidateChatIdTest(unittest.TestCase):
    def test_accepts_every_chat_id_shape(self) -> None:
        for chat_id in (GROUP, ONE_ON_ONE, MEETING, SELF):
            self.assertEqual(validate_chat_id(chat_id), chat_id)

    def test_strips_quotes_and_spaces(self) -> None:
        self.assertEqual(validate_chat_id(f"  '{GROUP}' "), GROUP)
        self.assertEqual(validate_chat_id(f'"{GROUP}"'), GROUP)

    def test_accepts_percent_encoded_ids(self) -> None:
        # Copié depuis un lien Teams (threadId=19%3A…%40thread.v2) : décodé une fois.
        for chat_id in (GROUP, ONE_ON_ONE, MEETING, SELF):
            encoded = urllib.parse.quote(chat_id, safe="")
            self.assertNotEqual(encoded, chat_id)
            self.assertEqual(validate_chat_id(encoded), chat_id)
        self.assertEqual(validate_chat_id(GROUP.replace(":", "%3a").replace("@", "%40")), GROUP)
        self.assertEqual(validate_chat_id(f" '{urllib.parse.quote(GROUP, safe='')}' "), GROUP)

    def test_rejects_encoded_ids_that_decode_to_a_bad_path(self) -> None:
        for bad in (
            "19%253Aabc%2540thread.v2",  # encodé deux fois
            "19%3Aabc%2F..%2Fme%40thread.v2",
            "19%3Aabc%40thread.v2%2Fmessages",
            "19%3Aabc%40thread.v2%3F%24top%3D1",
            "19%3Aabc%40thread.v2%23x",
            "19%3Aabc%20%40thread.v2",
            "%",
        ):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                validate_chat_id(bad)

    def test_rejects_anything_leaving_the_path_segment(self) -> None:
        for bad in (
            "",
            "19:abc/../me/messages",
            "19:abc@thread.v2/messages",
            "19:abc@thread.v2?$top=1",
            "19:abc@thread.v2#x",
            "19:abc%2F@thread.v2",
            "19:a..b@thread.v2",
            "abc@thread.v2",
            "19:abc @thread.v2",
        ):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                validate_chat_id(bad)

    def test_other_ids_keep_the_strict_upstream_check(self) -> None:
        with self.assertRaises(ValueError):
            validate_graph_id(GROUP, "message_id")


class ChatToolsTest(unittest.TestCase):
    def test_list_messages_reads_the_chat_path(self) -> None:
        get = mock.AsyncMock(
            return_value={
                "value": [
                    {
                        "id": "1",
                        "body": {"contentType": "text", "content": "Maintenance ce soir"},
                        "from": {"user": {"displayName": "Valentin AUCLERC"}},
                        "createdDateTime": "2026-12-11T06:47:37Z",
                    },
                    {"id": "2", "body": {"content": ""}},
                ]
            }
        )
        with mock.patch.object(chats, "graph_get", get):
            result = asyncio.run(
                chats.chat_list_messages(
                    chats.ChatMessagesInput(chat_id=GROUP, max_results=5), CONTEXT
                )
            )
        self.assertEqual(get.await_args.args[1], f"/chats/{GROUP}/messages")
        self.assertEqual(len(result), 1)

    def test_list_members_and_send_use_the_same_check(self) -> None:
        get = mock.AsyncMock(return_value={"value": []})
        post = mock.AsyncMock(return_value={"id": "42", "webUrl": ""})
        with (
            mock.patch.object(chats, "graph_get", get),
            mock.patch.object(chats, "graph_post", post),
        ):
            asyncio.run(
                chats.chat_list_members(chats.ChatMembersInput(chat_id=ONE_ON_ONE), CONTEXT)
            )
            sent = asyncio.run(
                chats.chat_send_message(
                    chats.SendChatMessageInput(chat_id=MEETING, message_html="<p>ok</p>"), CONTEXT
                )
            )
        self.assertEqual(get.await_args.args[1], f"/chats/{ONE_ON_ONE}/members")
        self.assertEqual(post.await_args.args[1], f"/chats/{MEETING}/messages")
        self.assertEqual(sent["status"], "sent")

    def test_percent_encoded_id_reads_the_decoded_chat_path(self) -> None:
        get = mock.AsyncMock(return_value={"value": []})
        with mock.patch.object(chats, "graph_get", get):
            asyncio.run(
                chats.chat_list_messages(
                    chats.ChatMessagesInput(chat_id=urllib.parse.quote(GROUP, safe="")), CONTEXT
                )
            )
        self.assertEqual(get.await_args.args[1], f"/chats/{GROUP}/messages")

    def test_bad_id_never_reaches_graph(self) -> None:
        get = mock.AsyncMock()
        with mock.patch.object(chats, "graph_get", get), self.assertRaises(ValueError):
            asyncio.run(
                chats.chat_list_messages(
                    chats.ChatMessagesInput(chat_id="19:x@thread.v2/../../me"), CONTEXT
                )
            )
        get.assert_not_awaited()


if __name__ == "__main__":
    unittest.main()
