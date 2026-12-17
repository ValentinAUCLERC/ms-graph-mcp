"""OData sanitisation helpers for Microsoft Graph API queries."""

from __future__ import annotations

import re
from urllib.parse import unquote as _unquote_chat_id

# Graph API object IDs are alphanumeric with hyphens, underscores, dots,
# equals, plus, and forward-slash (base64 segments).
_GRAPH_ID_RE = re.compile(r"^[a-zA-Z0-9\-_\.=+/]+$")

# Allowed mail-folder slugs for the /mailFolders/{slug} path segment.
_VALID_FOLDERS = frozenset({"inbox", "sentitems", "drafts", "deleteditems", "junkemail", "all"})

# Allowed To-Do task statuses for OData $filter.
_VALID_TASK_STATUSES = frozenset({"notStarted", "inProgress", "completed", "all"})


def escape_odata_string(value: str) -> str:
    """Escape a value for use inside OData single-quoted string literals.

    OData uses doubled single-quotes as the escape sequence for a literal
    single-quote inside a string, e.g.  ``name eq 'O''Brien'``.
    """
    return value.replace("'", "''")


def validate_graph_id(value: str, param_name: str = "id") -> str:
    """Validate that *value* looks like a Microsoft Graph object ID.

    Raises ``ValueError`` if the value contains characters that could be
    used for path traversal or injection.
    """
    if not _GRAPH_ID_RE.match(value) or ".." in value:
        raise ValueError(f"Invalid Graph API ID for {param_name}: {value!r}")
    return value


def validate_mail_folder(value: str) -> str:
    """Return *value* if it is a recognised mail-folder slug, else raise."""
    lower = value.lower()
    if lower not in _VALID_FOLDERS:
        raise ValueError(f"Unknown mail folder: {value!r}")
    return lower


def validate_task_status(value: str) -> str:
    """Return *value* if it is a valid To-Do task status, else raise."""
    if value not in _VALID_TASK_STATUSES:
        raise ValueError(f"Unknown task status: {value!r}")
    return value


# fork: validateur dédié aux ids de chat Teams (issue amont #71).
# Teams chat ids: « 19:<hex>@thread.v2 », « 19:<guid>_<guid>@unq.gbl.spaces »,
# « 19:meeting_<base64>@thread.v2 », « 48:notes » (conversation avec soi-même).
# Un id recopié d'un lien Teams arrive encodé (19%3A…%40thread.v2) : décodé une
# fois, puis validé comme les autres.
_CHAT_ID_RE = re.compile(r"^[0-9]+:[A-Za-z0-9\-_.=@:]+$")


def validate_chat_id(value: str, param_name: str = "chat_id") -> str:
    """Valide un id de chat Teams (« : » et « @ » autorisés, rien qui sorte du segment)."""
    cleaned = value.strip()
    if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in "'\"":
        cleaned = cleaned[1:-1].strip()
    if "%" in cleaned:
        decoded = _unquote_chat_id(cleaned)
        if _CHAT_ID_RE.match(decoded) and ".." not in decoded:
            cleaned = decoded
    if not _CHAT_ID_RE.match(cleaned) or ".." in cleaned:
        raise ValueError(
            f"Invalid Teams chat id for {param_name}: {cleaned} "
            "(expected the id returned by chat_list, e.g. 19:...@thread.v2, sent unquoted)"
        )
    return cleaned
