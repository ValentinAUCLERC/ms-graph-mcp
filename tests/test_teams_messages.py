"""fork: lecture des messages Teams sur des réponses Graph à la forme réelle.

Les charges utiles reprennent la structure relevée sur le tenant Intrapole le
2026-12-17 (clés, imbrication, null), avec des valeurs inventées :

- hit de ``/search/query`` : ``summary`` à côté de ``resource``, auteur dans
  ``from.emailAddress``, lien ``webLink``, ``chatId`` ou ``channelIdentity`` ;
- post de bot (Sentry, Workflows) : ``from.user`` à null, ``from.application``,
  corps réduit à ``<attachment id=…>``, carte adaptative en JSON dans
  ``attachments[].content``.

Le code amont 0.3.0 renvoyait texte, auteur et lien vides sur les hits, et
plantait (« 'NoneType' object has no attribute 'get' ») sur le post de bot.
"""

from __future__ import annotations

import json
from unittest.mock import AsyncMock, patch

import httpx

from ms_graph_mcp.chats import ChatMessagesInput, chat_list_messages
from ms_graph_mcp.teams import (
    GetChannelMessagesInput,
    GetJoinedTeamsInput,
    SearchTeamsMessagesInput,
    chat_list_channel_messages,
    chat_list_teams,
    chat_search_messages,
    html_to_text,
    message_text,
)

_CTX = {"access_token": "tok"}
CHAT_ID = (
    "19:aaaaaaaa-0000-0000-0000-000000000001_bbbbbbbb-0000-0000-0000-000000000002@unq.gbl.spaces"
)
TEAM_ID = "cccccccc-0000-0000-0000-000000000003"
CHANNEL_ID = "19:0123456789abcdef0123456789abcdef@thread.tacv2"


def _search_payload(*hits: dict) -> dict:
    return {
        "value": [
            {"searchTerms": ["x"], "hitsContainers": [{"hits": list(hits), "total": len(hits)}]}
        ]
    }


def _chat_hit(summary: str = "...le <c0>déploiement</c0> est passé") -> dict:
    return {
        "hitId": "AAMk…",
        "rank": 1,
        "summary": summary,
        "resource": {
            "@odata.type": "#microsoft.graph.chatMessage",
            "id": "1797499122431",
            "createdDateTime": "2026-12-17T09:18:44Z",
            "lastModifiedDateTime": "2026-12-17T09:18:44Z",
            "subject": "",
            "importance": "normal",
            "webLink": f"https://teams.microsoft.com/l/message/{CHAT_ID}/1797499122431?context=%7B%7D",
            "from": {"emailAddress": {"name": "Jeanne Martin", "address": "j.martin@example.fr"}},
            # Pour un chat, channelId ne fait que répéter l'id du chat, sans teamId.
            "channelIdentity": {"channelId": CHAT_ID},
            "etag": "1797499122431",
            "chatId": CHAT_ID,
        },
    }


def _channel_hit() -> dict:
    hit = _chat_hit("Nouvelle erreur sur <c0>api-clients</c0>")
    hit["resource"].update(
        {
            "id": "1797400000001",
            "from": {"emailAddress": {"name": "Sentry @ Intrapole"}},
            "channelIdentity": {"channelId": CHANNEL_ID, "teamId": TEAM_ID},
            "chatId": CHANNEL_ID,
        }
    )
    return hit


SENTRY_CARD = {
    "type": "AdaptiveCard",
    "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
    "version": "1.4",
    "msTeams": {"width": "Full"},
    "body": [
        {
            "type": "TextBlock",
            "size": "Large",
            "weight": "Bolder",
            "wrap": True,
            "text": "TypeError: Cannot read properties of undefined",
        },
        {
            "type": "FactSet",
            "facts": [
                {"title": "Projet", "value": "api-clients"},
                {"title": "Env", "value": "prod"},
            ],
        },
        {
            "type": "ColumnSet",
            "columns": [
                {"type": "Column", "items": [{"type": "TextBlock", "text": "12 événements"}]},
                {
                    "type": "Column",
                    "items": [
                        {
                            "type": "RichTextBlock",
                            "inlines": [
                                {"type": "TextRun", "text": "depuis "},
                                {"type": "TextRun", "text": "10:02"},
                            ],
                        }
                    ],
                },
            ],
        },
        {
            "type": "ActionSet",
            "actions": [
                {
                    "type": "Action.OpenUrl",
                    "title": "Ouvrir dans Sentry",
                    "url": "https://sentry.example.fr/issues/42/",
                }
            ],
        },
    ],
    "actions": [],
}


def _bot_post(card: dict | None = None) -> dict:
    return {
        "id": "1797400000001",
        "replyToId": None,
        "messageType": "message",
        "createdDateTime": "2026-12-17T10:02:00Z",
        "deletedDateTime": None,
        "subject": None,
        "importance": "normal",
        "webUrl": f"https://teams.microsoft.com/l/message/{CHANNEL_ID}/1797400000001",
        "from": {
            "device": None,
            "user": None,
            "application": {
                "@odata.type": "#microsoft.graph.teamworkApplicationIdentity",
                "id": "dddddddd-0000-0000-0000-000000000004",
                "displayName": "Sentry @ Intrapole",
                "applicationIdentityType": "bot",
            },
        },
        "body": {
            "contentType": "html",
            "content": '<attachment id="0123456789abcdef0123456789abcdef"></attachment>',
        },
        "attachments": [
            {
                "id": "0123456789abcdef0123456789abcdef",
                "contentType": "application/vnd.microsoft.card.adaptive",
                "contentUrl": None,
                "content": json.dumps(card or SENTRY_CARD),
                "name": None,
                "thumbnailUrl": None,
                "teamsAppId": None,
            }
        ],
    }


def _user_post(**extra) -> dict:
    post = {
        "id": "1797400000002",
        "messageType": "message",
        "createdDateTime": "2026-12-17T10:05:00Z",
        "deletedDateTime": None,
        "subject": "Mise en prod",
        "importance": "high",
        "webUrl": "https://teams.microsoft.com/l/message/x/1797400000002",
        "from": {
            "device": None,
            "application": None,
            "user": {"id": "u1", "displayName": "Jeanne Martin", "userIdentityType": "aadUser"},
        },
        "body": {
            "contentType": "html",
            "content": (
                '<p><at id="0">Paul</at> c&#39;est déployé <emoji id="1f44d" alt="👍" title="ok"></emoji></p>'
                '<p>Voir <a href="https://intrabot.example.fr/pr/100">la PR</a></p>'
            ),
        },
        "attachments": [],
    }
    post.update(extra)
    return post


def _http_error(status: int, body: dict | None = None) -> httpx.HTTPStatusError:
    request = httpx.Request("GET", "https://graph.microsoft.com/v1.0/x")
    response = httpx.Response(status, request=request, json=body or {})
    return httpx.HTTPStatusError("boom", request=request, response=response)


# ── search ────────────────────────────────────────────────────────────────────


async def test_search_reads_summary_author_link_and_chat_location():
    with patch(
        "ms_graph_mcp.teams.graph_post", new=AsyncMock(return_value=_search_payload(_chat_hit()))
    ):
        result = await chat_search_messages(SearchTeamsMessagesInput(query="déploiement"), _CTX)
    assert result == [
        {
            "id": "1797499122431",
            "excerpt": "...le déploiement est passé",
            "from": "Jeanne Martin",
            "created_at": "2026-12-17T09:18:44Z",
            "web_url": f"https://teams.microsoft.com/l/message/{CHAT_ID}/1797499122431?context=%7B%7D",
            "from_email": "j.martin@example.fr",
            "chat_id": CHAT_ID,
        }
    ]


async def test_search_channel_hit_gives_team_and_channel_not_chat():
    with patch(
        "ms_graph_mcp.teams.graph_post", new=AsyncMock(return_value=_search_payload(_channel_hit()))
    ):
        [hit] = await chat_search_messages(SearchTeamsMessagesInput(query="api-clients"), _CTX)
    assert hit["team_id"] == TEAM_ID
    assert hit["channel_id"] == CHANNEL_ID
    assert "chat_id" not in hit
    assert hit["from"] == "Sentry @ Intrapole"
    assert "from_email" not in hit
    assert hit["excerpt"] == "Nouvelle erreur sur api-clients"


async def test_search_empty_summary_is_filled_from_the_message_itself():
    get = AsyncMock(return_value=_bot_post())
    hit = _channel_hit()
    hit["summary"] = ""
    with (
        patch("ms_graph_mcp.teams.graph_post", new=AsyncMock(return_value=_search_payload(hit))),
        patch("ms_graph_mcp.teams.graph_get", new=get),
    ):
        [result] = await chat_search_messages(SearchTeamsMessagesInput(query="x"), _CTX)
    assert get.call_args.args[1] == f"/teams/{TEAM_ID}/channels/{CHANNEL_ID}/messages/1797400000001"
    assert result["excerpt"].startswith("TypeError: Cannot read properties of undefined")
    assert result["from_type"] == "bot"


async def test_search_fill_failure_keeps_the_hit():
    hit = _chat_hit("")
    with (
        patch("ms_graph_mcp.teams.graph_post", new=AsyncMock(return_value=_search_payload(hit))),
        patch("ms_graph_mcp.teams.graph_get", new=AsyncMock(side_effect=_http_error(404))),
    ):
        [result] = await chat_search_messages(SearchTeamsMessagesInput(query="x"), _CTX)
    assert result["excerpt"] == ""
    assert result["chat_id"] == CHAT_ID


async def test_search_403_names_both_permissions_and_relays_graph():
    error = _http_error(
        403,
        {
            "error": {
                "code": "Forbidden",
                "message": "Access to ChatMessage in Graph API requires ChannelMessage.Read.All",
            }
        },
    )
    with patch("ms_graph_mcp.teams.graph_post", new=AsyncMock(side_effect=error)):
        result = await chat_search_messages(SearchTeamsMessagesInput(query="x"), _CTX)
    assert result["error"] == "SCOPE_DENIED"
    assert result["scope"] == "Chat.Read and ChannelMessage.Read.All"
    assert "Microsoft Graph said: Access to ChatMessage" in result["message"]
    assert result["graph_code"] == "Forbidden"


# ── channel messages ──────────────────────────────────────────────────────────


async def test_channel_bot_post_no_longer_crashes_and_reads_the_card():
    payload = {"value": [_bot_post()]}
    with patch("ms_graph_mcp.teams.graph_get", new=AsyncMock(return_value=payload)) as get:
        [msg] = await chat_list_channel_messages(
            GetChannelMessagesInput(team_id=TEAM_ID, channel_id=CHANNEL_ID), _CTX
        )
    assert "$select" not in get.call_args.kwargs, "with $select Graph drops attachments"
    assert msg["from"] == "Sentry @ Intrapole"
    assert msg["from_type"] == "bot"
    assert msg["body"] == (
        "TypeError: Cannot read properties of undefined\n"
        "Projet: api-clients\n"
        "Env: prod\n"
        "12 événements\n"
        "depuis 10:02\n"
        "Ouvrir dans Sentry: https://sentry.example.fr/issues/42/"
    )
    assert "<attachment" not in msg["body"]


async def test_channel_user_post_html_becomes_text():
    with patch(
        "ms_graph_mcp.teams.graph_get", new=AsyncMock(return_value={"value": [_user_post()]})
    ):
        [msg] = await chat_list_channel_messages(
            GetChannelMessagesInput(team_id=TEAM_ID, channel_id=CHANNEL_ID), _CTX
        )
    assert msg["from"] == "Jeanne Martin"
    assert "from_type" not in msg
    assert msg["body"] == "@Paul c'est déployé 👍\nVoir la PR (https://intrabot.example.fr/pr/100)"
    assert msg["subject"] == "Mise en prod"
    assert msg["importance"] == "high"


async def test_channel_skips_system_events_and_deleted_messages():
    system = _user_post(
        id="s",
        messageType="systemEventMessage",
        body={"contentType": "html", "content": "<systemEventMessage/>"},
    )
    deleted = _user_post(id="d", deletedDateTime="2026-12-17T11:00:00Z")
    payload = {"value": [system, deleted, _user_post()]}
    with patch("ms_graph_mcp.teams.graph_get", new=AsyncMock(return_value=payload)):
        result = await chat_list_channel_messages(
            GetChannelMessagesInput(team_id=TEAM_ID, channel_id=CHANNEL_ID), _CTX
        )
    assert [m["id"] for m in result] == ["1797400000002"]


async def test_channel_errors_are_structured_with_the_channel_permission():
    with patch("ms_graph_mcp.teams.graph_get", new=AsyncMock(side_effect=_http_error(403))):
        result = await chat_list_channel_messages(
            GetChannelMessagesInput(team_id=TEAM_ID, channel_id=CHANNEL_ID), _CTX
        )
    assert result["error"] == "SCOPE_DENIED"
    assert result["scope"] == "ChannelMessage.Read.All"


async def test_list_teams_403_is_structured_not_raised():
    with patch("ms_graph_mcp.teams.graph_get", new=AsyncMock(side_effect=_http_error(403))):
        result = await chat_list_teams(GetJoinedTeamsInput(), _CTX)
    assert result["error"] == "SCOPE_DENIED"
    assert result["scope"] == "Team.ReadBasic.All"


# ── chats (same helpers) ──────────────────────────────────────────────────────


async def test_chat_bot_message_gets_author_and_card_text():
    workflow = _bot_post(
        card={"type": "AdaptiveCard", "body": [{"type": "TextBlock", "text": "Formulaire reçu"}]}
    )
    workflow["from"]["application"]["displayName"] = "Workflows"
    with patch("ms_graph_mcp.chats.graph_get", new=AsyncMock(return_value={"value": [workflow]})):
        [msg] = await chat_list_messages(ChatMessagesInput(chat_id=CHAT_ID), _CTX)
    assert msg["from"] == "Workflows"
    assert msg["from_type"] == "bot"
    assert msg["body"] == "Formulaire reçu"


async def test_chat_system_event_reported_as_unknown_future_value_is_dropped():
    # Forme réelle (8 messages sur 20 d'un chat de réunion) : messageType
    # « unknownFutureValue », corps <systemEventMessage/>, from null.
    system = _user_post(
        id="sys",
        messageType="unknownFutureValue",
        body={"contentType": "html", "content": "<systemEventMessage/>"},
        **{"from": None},
    )
    texty = _user_post(id="future", messageType="unknownFutureValue")
    payload = {"value": [system, texty]}
    with patch("ms_graph_mcp.chats.graph_get", new=AsyncMock(return_value=payload)):
        result = await chat_list_messages(ChatMessagesInput(chat_id=CHAT_ID), _CTX)
    assert [m["id"] for m in result] == ["future"]


async def test_chat_system_event_with_html_body_is_dropped():
    system = _user_post(
        messageType="systemEventMessage",
        body={"contentType": "html", "content": "<systemEventMessage/>"},
    )
    with patch(
        "ms_graph_mcp.chats.graph_get",
        new=AsyncMock(return_value={"value": [system, _user_post(id="ok")]}),
    ):
        result = await chat_list_messages(ChatMessagesInput(chat_id=CHAT_ID), _CTX)
    assert [m["id"] for m in result] == ["ok"]


# ── rendering helpers ─────────────────────────────────────────────────────────


def test_html_lists_images_and_entities():
    html = '<div>Points :<ul><li>un &amp; deux</li><li>trois</li></ul><img alt="schema.png" src="x"></div>'
    assert html_to_text(html) == "Points :\n- un & deux\n- trois\n[image: schema.png]"


def test_link_whose_text_is_the_url_is_not_repeated():
    assert html_to_text('<a href="https://x.fr/a">https://x.fr/a</a>') == "https://x.fr/a"


def test_file_and_quote_attachments():
    m = _user_post(
        body={
            "contentType": "html",
            "content": '<attachment id="q"></attachment>Oui<attachment id="f"></attachment>',
        },
        attachments=[
            {
                "id": "q",
                "contentType": "messageReference",
                "content": json.dumps({"messagePreview": "On livre ?"}),
            },
            {
                "id": "f",
                "contentType": "reference",
                "name": "devis.pdf",
                "contentUrl": "https://example.sharepoint.com/devis.pdf",
                "content": None,
            },
        ],
    )
    assert (
        message_text(m)
        == "Oui\n[quote] On livre ?\n[file: devis.pdf] https://example.sharepoint.com/devis.pdf"
    )


def test_long_messages_are_capped():
    m = _user_post(body={"contentType": "text", "content": "x" * 5000})
    text = message_text(m)
    assert len(text) == 2000
    assert text.endswith("…")
