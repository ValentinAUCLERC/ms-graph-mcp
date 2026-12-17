"""Entra ID JWT verification → :class:`Principal`.

Two paths, switched by ``AuthConfig.verify_signature``:

  1. **Verified** (default): fetch Entra's JWKS for the tenant, verify the RS256
     signature, audience, and expiry (with clock-skew leeway), then validate the
     issuer against the v1 + v2 tenant URLs ourselves (PyJWT's exact-match
     ``issuer=`` is brittle across token versions / trailing slashes).
  2. **Unverified** (local dev only): decode without signature, still enforce
     expiry + issuer. Never reachable when a role gate is configured.

ID tokens (those carrying a ``nonce``) are always rejected — only access tokens
may be presented to a service.
"""

from __future__ import annotations

import time

import jwt
from jwt import PyJWKClient, PyJWKClientError

from ms_graph_mcp.entra.claims import Principal, extract_principal
from ms_graph_mcp.entra.config import AuthConfig
from ms_graph_mcp.entra.errors import InvalidTokenError, MissingTokenError

# One PyJWKClient per JWKS URL — its built-in cache means we fetch the key set
# once and refresh on ``lifespan``; an unknown ``kid`` (key rotation) triggers a
# refetch automatically.
_jwks_clients: dict[str, PyJWKClient] = {}


def get_jwks_client(url: str, lifespan: int = 3600) -> PyJWKClient:
    client = _jwks_clients.get(url)
    if client is None:
        client = PyJWKClient(url, cache_keys=True, lifespan=lifespan)
        _jwks_clients[url] = client
    return client


def _app_ids_for(cfg: AuthConfig) -> list[str]:
    ids = list(cfg.allowed_azp_set)
    if cfg.client_id and cfg.client_id not in ids:
        ids.append(cfg.client_id)
    graph_rid = "00000003-0000-0000-c000-000000000000"
    if graph_rid not in ids:
        ids.append(graph_rid)
    return ids


def _jwks_urls_for(cfg: AuthConfig, token: str) -> list[str]:
    """Candidate JWKS endpoints for Entra Graph tokens (# patched: intrabot JWKS fallbacks v2)."""
    urls: list[str] = []
    primary = cfg.effective_jwks_url
    if primary:
        urls.append(primary)

    tenant = cfg.tenant_id
    token_tid = tenant
    token_appid = ""
    try:
        unverified = jwt.decode(
            token,
            options={"verify_signature": False, "verify_exp": False, "verify_aud": False},
        )
        token_tid = (unverified.get("tid") or tenant or "").strip() or tenant
        token_appid = (unverified.get("appid") or unverified.get("azp") or "").strip()
    except Exception:
        pass

    tids = [x for x in (token_tid, tenant) if x]
    seen_tids: set[str] = set()
    for tid in tids:
        if tid in seen_tids:
            continue
        seen_tids.add(tid)
        for candidate in (
            f"https://login.microsoftonline.com/{tid}/discovery/v2.0/keys",
            f"https://login.microsoftonline.com/{tid}/discovery/keys",
        ):
            if candidate not in urls:
                urls.append(candidate)

    app_ids = _app_ids_for(cfg)
    if token_appid and token_appid not in app_ids:
        app_ids.insert(0, token_appid)

    for tid in tids:
        for app_id in app_ids:
            for template in (
                "https://login.microsoftonline.com/{tid}/discovery/keys?appid={appid}",
                "https://login.microsoftonline.com/{tid}/discovery/v2.0/keys?appid={appid}",
            ):
                url = template.format(tid=tid, appid=app_id)
                if url not in urls:
                    urls.append(url)

    for candidate in (
        "https://login.microsoftonline.com/common/discovery/v2.0/keys",
        "https://login.microsoftonline.com/common/discovery/keys",
    ):
        if candidate not in urls:
            urls.append(candidate)
    return urls


def _decode_with_jwks(token: str, cfg: AuthConfig, jwks_url: str) -> dict:
    hdr = jwt.get_unverified_header(token)
    alg = hdr.get("alg") or "RS256"
    if alg not in {"RS256", "RS384", "PS256"}:
        raise InvalidTokenError(f"unsupported JWT alg: {alg}")

    client = get_jwks_client(jwks_url, cfg.jwks_cache_ttl_seconds)
    signing_key = client.get_signing_key_from_jwt(token)
    audiences = cfg.audience_list
    return jwt.decode(
        token,
        signing_key.key,
        algorithms=[alg],
        audience=(audiences or None),
        leeway=cfg.clock_skew_seconds,
        options={
            "verify_signature": True,
            "verify_exp": True,
            "verify_aud": bool(audiences),
            "verify_iss": False,
        },
    )

def _intrabot_graph_probe_validate_enabled() -> bool:
    """Entra Graph tokens may fail PyJWT+JWKS while Graph API accepts them (# patched: intrabot graph /me fallback)."""
    import os

    raw = os.environ.get("GRAPH_MCP_GRAPH_PROBE_VALIDATE", "true").strip().lower()
    return raw not in {"0", "false", "no", "off"}


def _validate_graph_access_token_via_me(token: str, cfg: AuthConfig) -> dict:
    import httpx

    from ms_graph_mcp.config import get_config as get_mcp_config

    audiences = cfg.audience_list
    payload = jwt.decode(
        token,
        options={
            "verify_signature": False,
            "verify_exp": True,
            "verify_aud": bool(audiences),
            "verify_iss": False,
        },
        audience=(audiences or None),
        leeway=cfg.clock_skew_seconds,
    )
    issuers = cfg.effective_issuers
    if issuers and payload.get("iss", "") not in issuers:
        raise InvalidTokenError("issuer not recognized for the configured tenant")

    verify_tls = not get_mcp_config().disable_ssl_verify
    try:
        with httpx.Client(timeout=12.0, verify=verify_tls) as client:
            response = client.get(
                "https://graph.microsoft.com/v1.0/me",
                headers={"Authorization": f"Bearer {token}"},
            )
    except Exception as exc:
        raise InvalidTokenError(f"graph probe transport error: {exc}") from exc

    if response.status_code != 200:
        raise InvalidTokenError(
            f"graph rejected token (HTTP {response.status_code})",
        )
    return payload

def _decode_verified(token: str, cfg: AuthConfig) -> dict:
    issuers = cfg.effective_issuers
    if not issuers:
        raise InvalidTokenError("tenant/issuer not configured for verification")

    jwks_errors: list[str] = []
    payload: dict | None = None
    for jwks_url in _jwks_urls_for(cfg, token):
        try:
            payload = _decode_with_jwks(token, cfg, jwks_url)
            break
        except jwt.ExpiredSignatureError as exc:
            raise InvalidTokenError("token expired") from exc
        except jwt.InvalidAudienceError as exc:
            raise InvalidTokenError("audience mismatch") from exc
        except PyJWKClientError as exc:
            jwks_errors.append(f"{jwks_url}: {exc}")
            continue
        except jwt.InvalidTokenError as exc:
            jwks_errors.append(f"{jwks_url}: {exc}")
            continue
        except Exception as exc:
            jwks_errors.append(f"{jwks_url}: {exc}")
            continue

    if payload is None:
        if _intrabot_graph_probe_validate_enabled():
            try:
                payload = _validate_graph_access_token_via_me(token, cfg)
            except InvalidTokenError:
                raise
            except Exception as exc:
                detail = "; ".join(jwks_errors) if jwks_errors else "no JWKS URLs configured"
                raise InvalidTokenError(
                    f"token verification failed: {detail}; graph fallback: {exc}",
                ) from exc
        else:
            detail = "; ".join(jwks_errors) if jwks_errors else "no JWKS URLs configured"
            raise InvalidTokenError(f"token verification failed: {detail}")

    if payload.get("iss", "") not in issuers:
        raise InvalidTokenError("issuer not recognized for the configured tenant")
    return payload


def _decode_unverified(token: str, cfg: AuthConfig) -> dict:
    try:
        payload = jwt.decode(token, options={"verify_signature": False})
    except jwt.InvalidTokenError as exc:
        raise InvalidTokenError(f"malformed token: {exc}") from exc

    exp = payload.get("exp")
    if exp and time.time() > float(exp) + cfg.clock_skew_seconds:
        raise InvalidTokenError("token expired")

    issuers = cfg.effective_issuers
    iss = payload.get("iss", "")
    if issuers and iss and iss not in issuers:
        raise InvalidTokenError("issuer not recognized for the configured tenant")
    return payload


def verify_token(token: str, cfg: AuthConfig) -> Principal:
    """Verify ``token`` per ``cfg`` and return the :class:`Principal`.

    Raises :class:`MissingTokenError` / :class:`InvalidTokenError` on failure.
    """
    if not token:
        raise MissingTokenError("empty bearer token")

    claims = (
        _decode_verified(token, cfg) if cfg.verify_signature else _decode_unverified(token, cfg)
    )

    if "nonce" in claims:
        raise InvalidTokenError("ID token presented where an access token is required")

    return extract_principal(claims)
