"""Tests de mail_move (intrabot_mail.py), exécutés au build de l'image.

Graph est simulé par un httpx.MockTransport : aucun appel réseau. Le faux Graph
reprend la boîte de test_intrabot_mail_search.py (arbre de dossiers paginé) et
ajoute ce que mail_move appelle : ``POST /me/messages/{id}/move`` (201 + message
avec un NOUVEL id, comme le vrai) et ``GET /me/mailFolders/{id}`` (id de la corbeille).
    python -m unittest discover -s /tmp/tests -v
"""

from __future__ import annotations

import asyncio
import json
import re
import unittest
import urllib.parse
from typing import Any

import httpx
from test_intrabot_mail_search import ID_BRUIT, ID_INBOX, ID_NOTIF, FakeMailbox, mail

import ms_graph_mcp  # noqa: F401  (enregistre les outils)
from ms_graph_mcp import intrabot_mail as m
from ms_graph_mcp.allowlists import (
    ALL_TOOL_NAME_SET,
    READ_TOOL_NAME_SET,
    WRITE_TOOL_NAME_SET,
    resolve_write_tools,
)
from ms_graph_mcp.tooling import get_registry
from ms_graph_mcp.toolsets import filter_tool_names

CTX = {"access_token": "tok"}
ID_DELETED = "AAMkADDeleted="
ID_OLD = "AAMkADOld="
# Ids de message au format Graph (base64 : « = », « - », « _ », « + », « / »).
MSG_A = "AAMkAGMsgA-x_1AAA="
MSG_B = "AAMkAGMsgB+y/2AAA="
MSG_C = "AAMkAGMsgC3AAA="


class MoveMailbox(FakeMailbox):
    """Faux Graph de mail_search + déplacement de messages et lecture d'un dossier."""

    def __init__(self, page_size: int = 2) -> None:
        super().__init__(page_size)
        self.move_status: dict[str, int] = {}  # id → statut d'erreur forcé
        self.moves = 0

    def _locate(self, mid: str) -> tuple[str, dict] | None:
        for fid, folder in self.folders.items():
            for msg in folder["messages"]:
                if msg["id"] == mid:
                    return fid, msg
        return None

    def handler(self, request: httpx.Request) -> httpx.Response:
        raw_path = request.url.raw_path.decode().split("?", 1)[0].removeprefix("/v1.0")
        if request.method == "POST":
            self.calls.append(request)
            hit = re.fullmatch(r"/me/messages/([^/]+)/move", raw_path)
            if not hit:
                return httpx.Response(
                    405, json={"error": {"code": "MethodNotAllowed", "message": raw_path}}
                )
            mid = urllib.parse.unquote(hit.group(1))
            if status := self.move_status.get(mid):
                return httpx.Response(
                    status,
                    headers={"Retry-After": "3"},
                    json={"error": {"code": f"Error{status}", "message": "refusé"}},
                )
            dest = self._folder(json.loads(request.content)["destinationId"])
            found = self._locate(mid)
            if dest is None or found is None:
                return httpx.Response(
                    404, json={"error": {"code": "ErrorItemNotFound", "message": "nope"}}
                )
            src, msg = found
            self.folders[src]["messages"].remove(msg)
            self.moves += 1
            moved = dict(msg, id=f"{mid}-moved{self.moves}", parentFolderId=dest)
            self.folders[dest]["messages"].append(moved)
            return httpx.Response(201, json=moved)
        if hit := re.fullmatch(r"/me/mailFolders/([^/]+)", raw_path):
            self.calls.append(request)
            fid = self._folder(hit.group(1))
            if fid is None:
                return httpx.Response(
                    404, json={"error": {"code": "ErrorItemNotFound", "message": "nope"}}
                )
            if self.search_status:
                return httpx.Response(
                    self.search_status,
                    headers={"Retry-After": "3"},
                    json={"error": {"code": "ErrorX", "message": "refusé"}},
                )
            return httpx.Response(200, json={"id": fid})
        return super().handler(request)

    def posts(self) -> list[httpx.Request]:
        return [c for c in self.calls if c.method == "POST"]

    def folder_of(self, subject: str) -> str:
        return next(
            fid for fid, f in self.folders.items() for x in f["messages"] if x["subject"] == subject
        )


def mailbox(page_size: int = 2) -> MoveMailbox:
    """Boîte type : 7 dossiers de premier niveau (pages de 2), Notifications/Bruit, la corbeille
    (avec un sous-dossier « Vieux ») et trois messages A, B, C dans la boîte de réception."""
    box = MoveMailbox(page_size)
    box.add(
        ID_INBOX,
        "Boîte de réception",
        well_known="inbox",
        messages=(
            mail(MSG_A, "Alerte A", 7),
            mail(MSG_B, "Alerte B", 8),
            mail(MSG_C, "Alerte C", 9),
        ),
    )
    box.add("AAMkADSent=", "Éléments envoyés", well_known="sentitems")
    box.add("AAMkADDrafts=", "Brouillons", well_known="drafts")
    box.add(ID_DELETED, "Éléments supprimés", well_known="deleteditems")
    box.add(ID_OLD, "Vieux", ID_DELETED)
    box.add("AAMkADJunk=", "Courrier indésirable", well_known="junkemail")
    box.add("AAMkADArchive=", "Archives", well_known="archive")
    box.add(ID_NOTIF, "Notifications")
    box.add("AAMkADBuilds=", "Builds", ID_NOTIF)
    box.add(ID_BRUIT, "Bruit", ID_NOTIF)
    box.install()
    return box


def run(coro):
    return asyncio.run(coro)


def move(ids: Any, destination: str) -> dict:
    return run(m.mail_move(m.MoveEmailsInput(message_ids=ids, destination=destination), CTX))


def call(args: dict) -> dict:
    """Comme un appel MCP : arguments JSON validés par le registre."""
    return run(get_registry().call("mail_move", json.dumps(args), CTX))


def quoted(mid: str) -> str:
    return urllib.parse.quote(mid, safe="")


class MoveTest(unittest.TestCase):
    def test_single_message_to_a_well_known_folder(self) -> None:
        box = mailbox()
        res = move([MSG_A], "archive")
        self.assertNotIn("error", res)
        self.assertEqual((res["moved"], res["failed"], res["destination"]), (1, 0, "archive"))
        (r,) = res["results"]
        self.assertEqual((r["old_id"], r["ok"], r["subject"]), (MSG_A, True, "Alerte A"))
        self.assertTrue(r["new_id"])
        self.assertNotEqual(
            r["new_id"], MSG_A
        )  # le vrai Graph donne un nouvel id au message déplacé
        self.assertIn("new_id", res["note"])
        # Nom connu : aucun listing de dossiers, aucune lecture de la corbeille, un seul POST.
        self.assertEqual(box.paths(), [f"/me/messages/{quoted(MSG_A)}/move"])
        (post,) = box.posts()
        self.assertEqual(json.loads(post.content), {"destinationId": "archive"})
        self.assertEqual(post.headers["Authorization"], "Bearer tok")
        self.assertEqual(box.folder_of("Alerte A"), "AAMkADArchive=")

    def test_several_messages_to_a_subfolder_path(self) -> None:
        box = mailbox()
        res = move([MSG_A, MSG_B, MSG_C], "Notifications/Bruit")
        self.assertEqual((res["moved"], res["failed"]), (3, 0))
        self.assertEqual(res["destination"], "Notifications/Bruit")
        self.assertEqual([r["old_id"] for r in res["results"]], [MSG_A, MSG_B, MSG_C])
        self.assertEqual(
            [r["subject"] for r in res["results"]], ["Alerte A", "Alerte B", "Alerte C"]
        )
        self.assertEqual(len({r["new_id"] for r in res["results"]}), 3)
        for post in box.posts():
            self.assertEqual(json.loads(post.content), {"destinationId": ID_BRUIT})
        self.assertEqual(
            {box.folder_of(s) for s in ("Alerte A", "Alerte B", "Alerte C")}, {ID_BRUIT}
        )

    def test_path_is_resolved_once_per_call(self) -> None:
        box = mailbox()
        move([MSG_A, MSG_B, MSG_C], "notifications/BRUIT")
        paths = box.paths()
        resolution = [p for p in paths if not p.endswith("/move")]
        # 7 dossiers de premier niveau en pages de 2 (4 appels), les enfants de Notifications,
        # l'id de la corbeille : 6 lectures, puis les 3 déplacements, sans autre lecture.
        self.assertEqual(
            resolution,
            ["/me/mailFolders"] * 4
            + [
                f"/me/mailFolders/{quoted(ID_NOTIF)}/childFolders",
                "/me/mailFolders/deleteditems",
            ],
        )
        self.assertEqual(paths[:6], resolution)
        self.assertEqual(
            paths[6:], [f"/me/messages/{quoted(mid)}/move" for mid in (MSG_A, MSG_B, MSG_C)]
        )

    def test_message_ids_are_encoded_in_the_path(self) -> None:
        box = mailbox()
        move([MSG_B], "archive")
        (post,) = box.posts()
        self.assertEqual(post.url.raw_path.decode(), f"/v1.0/me/messages/{quoted(MSG_B)}/move")
        self.assertIn("%2F", post.url.raw_path.decode())  # « / » de l'id ne crée pas de segment

    def test_known_name_as_first_segment_and_case(self) -> None:
        box = mailbox()
        box.add("AAMkADClients=", "Clients", ID_INBOX)
        res = move([MSG_A], "Inbox/clients")
        self.assertEqual(res["moved"], 1)
        self.assertEqual(res["destination"], "Inbox/Clients")
        self.assertEqual(box.folder_of("Alerte A"), "AAMkADClients=")

    def test_through_the_registry_like_an_mcp_call(self) -> None:
        mailbox()
        res = call({"message_ids": [MSG_A, MSG_B], "destination": "Notifications/Bruit"})
        self.assertEqual(res["moved"], 2)
        json.dumps(res, ensure_ascii=False)  # sérialisable tel quel par server.py

    def test_a_single_id_given_as_a_string_is_accepted(self) -> None:
        mailbox()
        self.assertEqual(call({"message_ids": MSG_A, "destination": "archive"})["moved"], 1)

    def test_duplicate_ids_are_moved_once(self) -> None:
        box = mailbox()
        res = move([MSG_A, f" {MSG_A} ", f"'{MSG_A}'"], "archive")
        self.assertEqual((res["moved"], res["failed"], res["duplicates_ignored"]), (1, 0, 2))
        self.assertEqual(len(box.posts()), 1)


class DeletedItemsRefusedTest(unittest.TestCase):
    def assertRefused(self, res: dict, box: MoveMailbox) -> None:
        self.assertEqual(res["error"], "DESTINATION_REFUSED")
        self.assertFalse(res["retryable"])
        self.assertIn("ne supprime jamais", res["message"])
        self.assertEqual(box.posts(), [])  # aucun message déplacé
        self.assertEqual(box.folder_of("Alerte A"), ID_INBOX)

    def test_refused_by_well_known_name(self) -> None:
        for dest in (
            "deleteditems",
            " DeletedItems ",
            "recoverableitemsdeletions",
            "RecoverableItemsPurges",
        ):
            with self.subTest(dest=dest):
                box = mailbox()
                self.assertRefused(move([MSG_A], dest), box)
                self.assertEqual(box.calls, [])  # refusé sans aucun appel Graph

    def test_refused_by_well_known_first_segment(self) -> None:
        box = mailbox()
        self.assertRefused(move([MSG_A], "deleteditems/Vieux"), box)

    def test_refused_by_resolved_folder_id(self) -> None:
        # Nom affiché de la corbeille (boîte en français) : seul son id la reconnaît.
        box = mailbox()
        self.assertRefused(move([MSG_A], "Éléments supprimés"), box)
        self.assertIn("/me/mailFolders/deleteditems", box.paths())

    def test_refused_for_a_subfolder_of_deleted_items(self) -> None:
        box = mailbox()
        self.assertRefused(move([MSG_A, MSG_B], "éléments SUPPRIMÉS/vieux"), box)

    def test_refused_by_id_even_under_another_display_name(self) -> None:
        # Boîte en anglais : même corbeille, autre nom.
        box = mailbox()
        box.folders[ID_DELETED]["displayName"] = "Deleted Items"
        self.assertRefused(move([MSG_A], "deleted items"), box)

    def test_deleted_items_lookup_failure_moves_nothing(self) -> None:
        box = mailbox()
        box.search_status = 429  # la lecture de l'id de la corbeille est limitée
        res = move([MSG_A], "Notifications/Bruit")
        self.assertEqual(res["error"], "THROTTLED")
        self.assertEqual(box.posts(), [])


class DestinationErrorTest(unittest.TestCase):
    def test_unknown_folder_lists_available_folders(self) -> None:
        box = mailbox()
        res = move([MSG_A, MSG_B], "Inexistant")
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertFalse(res["retryable"])
        self.assertIn("Notifications", res["available_folders"])
        self.assertIn("« Inexistant »", res["message"])
        self.assertIn("mail_move", res["message"])
        self.assertNotIn("mail_search", res["message"])
        self.assertEqual(box.posts(), [])

    def test_unknown_subfolder_lists_its_siblings(self) -> None:
        box = mailbox()
        res = move([MSG_A], "Notifications/Inconnu")
        self.assertEqual(res["error"], "NOT_FOUND")
        self.assertEqual(res["available_subfolders"], ["Bruit", "Builds"])
        self.assertEqual(box.posts(), [])

    def test_all_and_empty_destination_are_invalid(self) -> None:
        for dest in ("all", " ALL ", "", " / "):
            with self.subTest(dest=dest):
                box = mailbox()
                self.assertEqual(move([MSG_A], dest)["error"], "INVALID_ARGUMENTS")
                self.assertEqual(box.posts(), [])


class PartialFailureTest(unittest.TestCase):
    def test_one_unknown_message_does_not_stop_the_others(self) -> None:
        box = mailbox()
        res = move([MSG_A, "AAMkAGGone=", MSG_C], "archive")
        self.assertNotIn("error", res)  # échec partiel : pas une erreur de l'appel
        self.assertEqual((res["moved"], res["failed"]), (2, 1))
        ok_a, gone, ok_c = res["results"]
        self.assertTrue(ok_a["ok"] and ok_c["ok"])
        self.assertEqual(
            (gone["old_id"], gone["ok"], gone["error"]), ("AAMkAGGone=", False, "NOT_FOUND")
        )
        self.assertNotIn("new_id", gone)
        self.assertIn("change d'id", gone["message"])
        self.assertEqual(len(box.posts()), 3)

    def test_nothing_moved_is_an_error(self) -> None:
        mailbox()
        res = move(["AAMkAGGone1=", "AAMkAGGone2="], "archive")
        self.assertEqual((res["error"], res["moved"], res["failed"]), ("NOTHING_MOVED", 0, 2))
        self.assertFalse(res["retryable"])
        self.assertNotIn("note", res)

    def test_graph_400_is_reported_per_message(self) -> None:
        box = mailbox()
        box.move_status[MSG_B] = 400
        res = move([MSG_A, MSG_B, MSG_C], "archive")
        self.assertEqual((res["moved"], res["failed"]), (2, 1))
        bad = res["results"][1]
        self.assertEqual(
            (bad["error"], bad["status_code"], bad["retryable"]), ("UPSTREAM_ERROR", 400, False)
        )
        self.assertEqual(len(box.posts()), 3)

    def test_throttling_stops_the_batch(self) -> None:
        box = mailbox()
        box.move_status[MSG_B] = 429
        res = move([MSG_A, MSG_B, MSG_C], "archive")
        self.assertEqual((res["moved"], res["failed"]), (1, 2))
        a, b, c = res["results"]
        self.assertTrue(a["ok"])
        self.assertEqual(
            (b["error"], b["retryable"], b["retry_after_seconds"]), ("THROTTLED", True, 3.0)
        )
        self.assertEqual((c["error"], c["retryable"], c["ok"]), ("NOT_ATTEMPTED", True, False))
        self.assertIn("3 s", c["message"])
        self.assertEqual(len(box.posts()), 2)  # C n'est pas tenté
        self.assertEqual(box.folder_of("Alerte C"), ID_INBOX)

    def test_access_denied_stops_the_batch(self) -> None:
        box = mailbox()
        box.move_status[MSG_A] = 403
        res = move([MSG_A, MSG_B], "archive")
        self.assertEqual(res["error"], "NOTHING_MOVED")
        self.assertEqual([r["error"] for r in res["results"]], ["ACCESS_DENIED", "NOT_ATTEMPTED"])
        self.assertEqual(len(box.posts()), 1)

    def test_time_budget_leaves_the_rest_not_attempted(self) -> None:
        box = mailbox()
        clock = iter([0.0, 1.0, m.MOVE_BUDGET_SECONDS + 1])
        real_now = m._now
        m._now = lambda: next(clock)
        try:
            res = move([MSG_A, MSG_B, MSG_C], "archive")
        finally:
            m._now = real_now
        self.assertEqual([r.get("error") for r in res["results"]], [None, None, "NOT_ATTEMPTED"])
        self.assertEqual(len(box.posts()), 2)


class IdValidationTest(unittest.TestCase):
    def test_malformed_ids_are_refused_before_any_call(self) -> None:
        for bad in ("../../me/drive", "id avec espaces", "", "AAMk?x=1", "AAMk#frag", "AAMk..A="):
            with self.subTest(bad=bad):
                box = mailbox()
                res = move([MSG_A, bad], "Notifications/Bruit")
                self.assertEqual(res["error"], "INVALID_ARGUMENTS")
                self.assertEqual(box.calls, [])  # ni résolution ni déplacement

    def test_list_size_is_checked_by_the_schema(self) -> None:
        for ids in ([], [f"AAMkAG{i}=" for i in range(m.MAX_MOVE_MESSAGES + 1)]):
            with self.subTest(count=len(ids)):
                box = mailbox()
                res = call({"message_ids": ids, "destination": "archive"})
                self.assertEqual(res["error"], "invalid_arguments")
                self.assertEqual(box.calls, [])

    def test_twenty_ids_are_accepted(self) -> None:
        box = mailbox()
        res = call(
            {
                "message_ids": [f"AAMkAG{i}=" for i in range(m.MAX_MOVE_MESSAGES)],
                "destination": "archive",
            }
        )
        self.assertEqual((res["failed"], res["error"]), (m.MAX_MOVE_MESSAGES, "NOTHING_MOVED"))
        self.assertEqual(len(box.posts()), m.MAX_MOVE_MESSAGES)

    def test_missing_destination_is_refused(self) -> None:
        mailbox()
        self.assertEqual(call({"message_ids": [MSG_A]})["error"], "invalid_arguments")


class RegistryTest(unittest.TestCase):
    def test_exposed_as_a_write_tool_only(self) -> None:
        self.assertIn("mail_move", WRITE_TOOL_NAME_SET)
        self.assertNotIn("mail_move", READ_TOOL_NAME_SET)
        self.assertIn("mail_move", ALL_TOOL_NAME_SET)
        spec = next(s for s in resolve_write_tools() if s.name == "mail_move")
        self.assertEqual(spec.fn.__module__, "ms_graph_mcp.intrabot_mail")
        # Même famille que mail_mark_read : écriture, non destructif.
        mark_read = next(s for s in resolve_write_tools() if s.name == "mail_mark_read")
        self.assertEqual(spec.annotations, mark_read.annotations)
        self.assertFalse(spec.annotations.read_only)
        self.assertFalse(spec.annotations.destructive)
        # Profil « core » (celui par défaut) et « mail » : le préfixe mail_ suffit.
        self.assertEqual(filter_tool_names(["mail_move"], "core"), ["mail_move"])
        self.assertEqual(filter_tool_names(["mail_move"], "mail"), ["mail_move"])

    def test_description_and_schema(self) -> None:
        spec = get_registry().get("mail_move")
        for words in (
            "never deletes",
            "Deleted Items",
            "new_id",
            "'Parent/Child'",
            "Mail.ReadWrite",
        ):
            self.assertIn(words, spec.description)
        self.assertNotIn("Atlas", spec.description)
        props = spec.parameters["properties"]
        self.assertEqual(set(props), {"message_ids", "destination"})
        self.assertEqual(props["message_ids"]["type"], "array")
        self.assertEqual(
            (props["message_ids"]["minItems"], props["message_ids"]["maxItems"]), (1, 20)
        )
        self.assertEqual(sorted(spec.parameters["required"]), ["destination", "message_ids"])
        self.assertNotIn("$ref", json.dumps(spec.parameters))


if __name__ == "__main__":
    unittest.main()
