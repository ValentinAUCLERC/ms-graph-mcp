"""Graph Teams tools — joined teams, channels, and message search.

fork: lecture des messages réécrite d'après les réponses réelles de Graph (relevées le
2026-12-17 sur le tenant Intrapole) :

- ``/search/query`` (chatMessage) ne renvoie ni ``body`` ni ``from.user`` ni ``webUrl`` :
  le texte est l'extrait ``summary`` du hit (parfois vide), l'auteur
  ``from.emailAddress.name``, le lien ``webLink`` (lien Teams), et la conversation est
  ``chatId`` ou ``channelIdentity`` (teamId + channelId) ;
- un message posté par un bot (Workflows, Sentry…) a ``from.user`` à ``null`` et
  ``from.application`` rempli ; son corps HTML n'est qu'une balise ``<attachment>``, le
  contenu est une carte adaptative (JSON) dans ``attachments[].content`` ;
- les corps sont du HTML Teams (``<p>``, ``<at>``, ``<emoji>``…), rendus en texte ici.

Helpers ``message_author`` / ``message_text`` partagés avec ``chats.py``.
"""

from __future__ import annotations

import asyncio
import json
import re
from html.parser import HTMLParser
from typing import Any

import httpx
from pydantic import BaseModel, Field

from ms_graph_mcp.client import graph_get, graph_post
from ms_graph_mcp.errors import graph_error_response
from ms_graph_mcp.tooling import READ_ONLY, tool

# fork: plafond par message (texte du corps + cartes), comme chat_list_messages.
MAX_MESSAGE_CHARS = 2000
# fork: hits sans extrait relus en entier, au plus ce nombre par recherche.
_MAX_EXCERPT_FILLS = 10


class SearchTeamsMessagesInput(BaseModel):
    query: str = Field(description="Search keywords to find in Teams messages")
    max_results: int = Field(10, description="Maximum messages to return")


class GetChannelMessagesInput(BaseModel):
    team_id: str = Field(description="The team ID")
    channel_id: str = Field(description="The channel ID")
    max_results: int = Field(20, description="Maximum messages to return")


class GetJoinedTeamsInput(BaseModel):
    max_results: int = Field(20, description="Maximum teams to return")


class GetTeamChannelsInput(BaseModel):
    team_id: str = Field(description="The team ID to list channels for")


# ── fork: message rendering ───────────────────────────────────────────────────

_BLOCK_TAGS = frozenset(
    {"p", "div", "br", "li", "ul", "ol", "tr", "table", "blockquote", "pre", "codeblock", "hr"}
    | {f"h{i}" for i in range(1, 7)}
)


class _TeamsHtml(HTMLParser):
    """Teams message HTML -> plain text (mentions, emoji, links and images kept)."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []
        self._href: str | None = None
        self._link_text: list[str] = []
        self._skip = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        a = dict(attrs)
        if tag in ("style", "script"):
            self._skip += 1
            return
        if tag in ("attachment", "systemeventmessage"):
            return
        if tag in _BLOCK_TAGS:
            self.parts.append("\n- " if tag == "li" else "\n")
        elif tag == "at":
            self.parts.append("@")
        elif tag == "emoji":
            self.parts.append(a.get("alt") or "")
        elif tag == "img":
            alt = (a.get("alt") or "").strip()
            self.parts.append(f"[image: {alt}]" if alt and alt.lower() != "image" else "[image]")
        elif tag == "a":
            self._href = a.get("href")
            self._link_text = []

    def handle_endtag(self, tag: str) -> None:
        if tag in ("style", "script"):
            self._skip = max(0, self._skip - 1)
        elif tag == "a" and self._href:
            text = "".join(self._link_text).strip()
            href = self._href
            if href.startswith(("http://", "https://")) and href.rstrip("/") != text.rstrip("/"):
                self.parts.append(f" ({href})")
            self._href = None
        elif tag in _BLOCK_TAGS:
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if self._skip:
            return
        self.parts.append(data)
        if self._href is not None:
            self._link_text.append(data)


def _tidy(text: str) -> str:
    # Teams wraps every line in its own <p>: blank lines carry nothing, drop them.
    lines = (re.sub(r"[ \t\u00a0]+", " ", line).strip() for line in text.splitlines())
    return "\n".join(line for line in lines if line)


def html_to_text(html: str) -> str:
    parser = _TeamsHtml()
    parser.feed(html or "")
    parser.close()
    return _tidy("".join(parser.parts))


def _card_lines(node: Any, out: list[str]) -> None:
    """Text of an Adaptive Card (TextBlock, RichTextBlock, FactSet, links), in order."""
    if isinstance(node, list):
        for item in node:
            _card_lines(item, out)
        return
    if not isinstance(node, dict):
        return
    kind = node.get("type")
    if kind == "TextBlock" and isinstance(node.get("text"), str):
        out.append(node["text"])
        return
    if kind == "RichTextBlock":
        runs = [i.get("text", "") for i in node.get("inlines") or [] if isinstance(i, dict)]
        out.append("".join(r for r in runs if isinstance(r, str)))
        return
    if kind == "FactSet":
        for fact in node.get("facts") or []:
            if isinstance(fact, dict):
                out.append(f"{fact.get('title', '')}: {fact.get('value', '')}".strip(": "))
        return
    if kind == "Action.OpenUrl" and node.get("url"):
        out.append(f"{node.get('title') or 'Link'}: {node['url']}")
        return
    # Containers (body, items, columns, actions, ShowCard's card…): walk every nested value.
    for value in node.values():
        if isinstance(value, (dict, list)):
            _card_lines(value, out)


def _attachment_lines(att: dict) -> list[str]:
    ctype = att.get("contentType") or ""
    raw = att.get("content")
    content: Any = raw
    if isinstance(raw, str) and raw[:1] in "{[":
        try:
            content = json.loads(raw)
        except ValueError:
            content = None
    if ctype == "application/vnd.microsoft.card.adaptive":
        lines: list[str] = []
        _card_lines(content, lines)
        return lines
    if ctype.startswith("application/vnd.microsoft.card.") and isinstance(content, dict):
        return [str(content[k]) for k in ("title", "subtitle", "text") if content.get(k)] + [
            f"{b.get('title')}: {b.get('value')}"
            for b in content.get("buttons") or []
            if isinstance(b, dict) and b.get("title") and b.get("value")
        ]
    if ctype == "messageReference" and isinstance(content, dict):
        preview = (content.get("messagePreview") or "").strip()
        return [f"[quote] {preview}"] if preview else []
    if ctype == "reference" or att.get("contentUrl"):
        name = att.get("name") or "file"
        return [f"[file: {name}] {att.get('contentUrl') or ''}".strip()]
    if att.get("name"):
        return [f"[attachment: {att['name']}]"]
    return []


def message_author(m: dict) -> tuple[str, str]:
    """(name, kind) of a chatMessage sender; kind is user, bot or ''."""
    sender = m.get("from") or {}
    user = sender.get("user") or {}
    if user.get("displayName"):
        return user["displayName"], "user"
    app = sender.get("application") or {}
    if app.get("displayName"):
        return app["displayName"], "bot"
    device = sender.get("device") or {}
    if device.get("displayName"):
        return device["displayName"], "device"
    return "", ""


def message_text(m: dict, limit: int = MAX_MESSAGE_CHARS) -> str:
    """Readable text of a chatMessage: HTML body as text, then its cards and files."""
    body = m.get("body") or {}
    content = body.get("content") or ""
    text = html_to_text(content) if body.get("contentType") == "html" else _tidy(content)
    extra = [
        line.strip()
        for att in m.get("attachments") or []
        if isinstance(att, dict)
        for line in _attachment_lines(att)
        if line and line.strip()
    ]
    full = "\n".join(part for part in [text, *extra] if part)
    return full if len(full) <= limit else full[: limit - 1] + "…"


def is_readable_message(m: dict) -> bool:
    """Real messages only: no system events (joins, calls, renames), no deleted messages."""
    if m.get("deletedDateTime"):
        return False
    kind = m.get("messageType")
    if kind in (None, "message"):
        return True
    # Without the Prefer: include-unknown-enum-members header, Graph reports
    # systemEventMessage as « unknownFutureValue » (evolvable enum). Seen on real chats:
    # body « <systemEventMessage/> », no sender. Keep one only if it carries text.
    return kind == "unknownFutureValue" and bool(message_text(m))


def _clean_summary(summary: str) -> str:
    # Search highlights come back as <c0>…</c0>, elisions as <ddd/>.
    text = re.sub(r"</?c\d+>", "", summary or "")
    text = text.replace("<ddd/>", "…")
    return html_to_text(text) if "<" in text else _tidy(text)


def _graph_failure(exc: httpx.HTTPStatusError, scope: str, tool_name: str) -> dict:
    """graph_error_response, plus Graph's own message for a 403.

    A 403 is not always a missing permission (not a member of the team or chat,
    tenant policy…). Graph's message tells which, and stops the model from
    sending the user after a permission that is already granted.
    """
    error = graph_error_response(exc, scope=scope, tool=tool_name)
    response = getattr(exc, "response", None)
    if getattr(response, "status_code", None) == 403 and isinstance(error, dict):
        try:
            detail = (response.json() or {}).get("error") or {}
        except ValueError:
            detail = {}
        if detail.get("message"):
            said = str(detail["message"])[:300]
            error["message"] = f"{error.get('message', '')} Microsoft Graph said: {said}".strip()
            error["graph_code"] = detail.get("code", "")
    return error


# ── tools ─────────────────────────────────────────────────────────────────────


def _hit(h: dict) -> dict:
    resource = h.get("resource") or {}
    sender = (resource.get("from") or {}).get("emailAddress") or {}
    channel = resource.get("channelIdentity") or {}
    hit: dict[str, Any] = {
        "id": resource.get("id", ""),
        "excerpt": _clean_summary(h.get("summary") or ""),
        "from": sender.get("name", ""),
        "created_at": resource.get("createdDateTime", ""),
        "web_url": resource.get("webLink") or resource.get("webUrl") or "",
    }
    if sender.get("address"):
        hit["from_email"] = sender["address"]
    if resource.get("subject"):
        hit["subject"] = resource["subject"]
    # A channel post carries teamId + channelId; for a chat message channelId only
    # repeats the chat id.
    if channel.get("teamId"):
        hit["team_id"] = channel["teamId"]
        hit["channel_id"] = channel.get("channelId", "")
    elif resource.get("chatId"):
        hit["chat_id"] = resource["chatId"]
    return hit


async def _fill_excerpt(token: str, hit: dict) -> None:
    """Hits with an empty summary: read the message itself (best effort)."""
    if hit.get("team_id"):
        path = f"/teams/{hit['team_id']}/channels/{hit['channel_id']}/messages/{hit['id']}"
    elif hit.get("chat_id"):
        path = f"/chats/{hit['chat_id']}/messages/{hit['id']}"
    else:
        return
    try:
        message = await graph_get(token, path)
    except httpx.HTTPError:
        return
    text = message_text(message, limit=500)
    if text:
        hit["excerpt"] = text
        name, kind = message_author(message)
        if kind == "bot":
            hit["from_type"] = "bot"
            hit["from"] = hit["from"] or name


@tool(
    description=(
        "Search Microsoft Teams messages the signed-in user can see, chats and channels, by "
        "keyword. Returns an excerpt, author, date, a Teams link, and where the message is: "
        "chat_id (read it with chat_list_messages) or team_id + channel_id (read it with "
        "chat_list_channel_messages). Use for 'what did someone say about X'. "
        "Requires Chat.Read and ChannelMessage.Read.All."
    ),
    annotations=READ_ONLY,
    aliases=("search_teams_messages",),
)
async def chat_search_messages(
    params: SearchTeamsMessagesInput, context: dict
) -> list[dict] | dict:
    token = context["access_token"]
    # Use Graph search API for cross-team message search
    search_body = {
        "requests": [
            {
                "entityTypes": ["chatMessage"],
                "query": {"queryString": params.query},
                "from": 0,
                "size": min(max(params.max_results, 1), 25),
            }
        ]
    }
    try:
        data = await graph_post(token, "/search/query", search_body)
    except httpx.HTTPStatusError as exc:
        # Previously this swallowed every non-200 and returned [], so a
        # permission problem was indistinguishable from "no messages match".
        return _graph_failure(exc, "Chat.Read and ChannelMessage.Read.All", "chat_search_messages")

    hits = [
        _hit(h)
        for result in data.get("value") or []
        for container in result.get("hitsContainers") or []
        for h in container.get("hits") or []
    ]
    empty = [h for h in hits if not h["excerpt"]][:_MAX_EXCERPT_FILLS]
    if empty:
        await asyncio.gather(*(_fill_excerpt(token, h) for h in empty))
    return hits


def _channel_message(m: dict) -> dict:
    name, kind = message_author(m)
    out: dict[str, Any] = {
        "id": m.get("id", ""),
        "from": name,
        "body": message_text(m),
        "created_at": m.get("createdDateTime", ""),
        "importance": m.get("importance") or "normal",
        "web_url": m.get("webUrl", ""),
    }
    if kind == "bot":
        out["from_type"] = "bot"
    if m.get("subject"):
        out["subject"] = m["subject"]
    return out


@tool(
    description=(
        "Read the most recent messages in one Teams channel, newest first, given a team id and "
        "channel id (from chat_search_messages, or chat_list_teams and chat_list_channels). "
        "Returns text, author, timestamp and importance; posts by bots and workflows (Sentry, "
        "Workflows…) come with the text of their cards. Replies in threads are not included. "
        "Requires ChannelMessage.Read.All."
    ),
    annotations=READ_ONLY,
    aliases=("get_channel_messages",),
)
async def chat_list_channel_messages(
    params: GetChannelMessagesInput, context: dict
) -> list[dict] | dict:
    token = context["access_token"]
    # fork: pas de $select. Avec lui, Graph ne renvoie que les champs listés et les
    # cartes des bots (attachments) disparaissent.
    try:
        data = await graph_get(
            token,
            f"/teams/{params.team_id}/channels/{params.channel_id}/messages",
            **{"$top": min(max(params.max_results, 1), 50)},
        )
    except httpx.HTTPStatusError as exc:
        return _graph_failure(exc, "ChannelMessage.Read.All", "chat_list_channel_messages")
    return [
        _channel_message(m)
        for m in (data.get("value") or [])
        if is_readable_message(m) and ((m.get("body") or {}).get("content") or m.get("attachments"))
    ]


@tool(
    description=(
        "List the Microsoft Teams the signed-in user is a member of, with id, name and "
        "description. Start here for anything scoped to a team — the returned team id is what "
        "chat_list_channels takes, and a channel id from that is what reading messages needs. "
        "Requires Team.ReadBasic.All."
    ),
    annotations=READ_ONLY,
    aliases=("get_joined_teams",),
)
async def chat_list_teams(params: GetJoinedTeamsInput, context: dict) -> list[dict] | dict:
    token = context["access_token"]
    try:
        data = await graph_get(
            token,
            "/me/joinedTeams",
            **{"$select": "id,displayName,description", "$top": params.max_results},
        )
    except httpx.HTTPStatusError as exc:
        return _graph_failure(exc, "Team.ReadBasic.All", "chat_list_teams")
    return [
        {
            "id": t.get("id", ""),
            "name": t.get("displayName", ""),
            "description": t.get("description", ""),
        }
        for t in (data.get("value") or [])
    ]


@tool(
    description=(
        "List the channels in one Microsoft Teams team, with id, name and description. Takes a "
        "team id from chat_list_teams. The returned channel id is what "
        "chat_list_channel_messages needs to read a conversation. Requires "
        "Channel.ReadBasic.All."
    ),
    annotations=READ_ONLY,
    aliases=("get_team_channels",),
)
async def chat_list_channels(params: GetTeamChannelsInput, context: dict) -> list[dict] | dict:
    token = context["access_token"]
    try:
        data = await graph_get(
            token,
            f"/teams/{params.team_id}/channels",
            **{"$select": "id,displayName,description"},
        )
    except httpx.HTTPStatusError as exc:
        return _graph_failure(exc, "Channel.ReadBasic.All", "chat_list_channels")
    return [
        {
            "id": c.get("id", ""),
            "name": c.get("displayName", ""),
            "description": c.get("description", ""),
        }
        for c in (data.get("value") or [])
    ]
