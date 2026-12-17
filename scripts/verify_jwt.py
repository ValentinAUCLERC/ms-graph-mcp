#!/usr/bin/env python3
"""Lit un access token Graph sur stdin et tente la validation comme le serveur.

Diagnostic d'un jeton refusé (401) : essaie chaque URL JWKS et dit laquelle valide.
Repris d'Intrabot (infra/ms-graph-mcp/intrabot-verify-jwt.py).
"""

from __future__ import annotations

import base64
import json
import sys

import jwt
from jwt import PyJWKClient

from ms_graph_mcp.config import get_config
from ms_graph_mcp.entra.jwt_verify import verify_token


def header(token: str) -> dict:
    part = token.split(".", 2)[0]
    pad = "=" * (-len(part) % 4)
    raw = base64.urlsafe_b64decode(part + pad)
    return json.loads(raw)


def try_jwks(token: str, jwks_url: str) -> str | None:
    try:
        client = PyJWKClient(jwks_url, cache_keys=True, lifespan=60)
        key = client.get_signing_key_from_jwt(token)
        cfg = get_config().to_auth_config()
        jwt.decode(
            token,
            key.key,
            algorithms=["RS256"],
            audience=cfg.audience_list or None,
            options={
                "verify_signature": True,
                "verify_exp": False,
                "verify_aud": bool(cfg.audience_list),
                "verify_iss": False,
            },
        )
        return None
    except Exception as exc:  # noqa: BLE001
        return f"{jwks_url}: {exc}"


def main() -> int:
    token = sys.stdin.read().strip()
    if not token:
        print("FAIL: empty token on stdin", file=sys.stderr)
        return 1

    try:
        hdr = header(token)
        print("header:", json.dumps(hdr, sort_keys=True))
    except Exception as exc:  # noqa: BLE001
        print("FAIL: malformed JWT header:", exc)
        return 1

    cfg = get_config().to_auth_config()
    tenant = get_config().tenant_id
    app_ids = list(cfg.allowed_azp_set)
    if cfg.client_id and cfg.client_id not in app_ids:
        app_ids.append(cfg.client_id)
    graph_rid = "00000003-0000-0000-c000-000000000000"
    if graph_rid not in app_ids:
        app_ids.append(graph_rid)
    try:
        payload = jwt.decode(token, options={"verify_signature": False, "verify_exp": False})
        token_app = (payload.get("appid") or payload.get("azp") or "").strip()
        if token_app and token_app not in app_ids:
            app_ids.insert(0, token_app)
        token_tid = (payload.get("tid") or tenant or "").strip() or tenant
    except Exception:
        token_tid = tenant

    candidates = [cfg.effective_jwks_url]
    for tid in (token_tid, tenant):
        if not tid:
            continue
        candidates.extend(
            [
                f"https://login.microsoftonline.com/{tid}/discovery/v2.0/keys",
                f"https://login.microsoftonline.com/{tid}/discovery/keys",
            ],
        )
        for app_id in app_ids:
            candidates.extend(
                [
                    f"https://login.microsoftonline.com/{tid}/discovery/keys?appid={app_id}",
                    f"https://login.microsoftonline.com/{tid}/discovery/v2.0/keys?appid={app_id}",
                ],
            )
    candidates.extend(
        [
            "https://login.microsoftonline.com/common/discovery/v2.0/keys",
            "https://login.microsoftonline.com/common/discovery/keys",
        ],
    )
    seen: set[str] = set()
    print("--- PyJWT signature probe (exp ignored) ---")
    for url in candidates:
        if url in seen:
            continue
        seen.add(url)
        err = try_jwks(token, url)
        print("OK" if err is None else "FAIL", url, "" if err is None else err)

    print("--- Graph GET /v1.0/me (fallback Intrabot) ---")
    try:
        import httpx

        cfg = get_config()
        verify_tls = not cfg.disable_ssl_verify
        with httpx.Client(timeout=12.0, verify=verify_tls) as client:
            me = client.get(
                "https://graph.microsoft.com/v1.0/me",
                headers={"Authorization": f"Bearer {token}"},
            )
        print("OK" if me.status_code == 200 else "FAIL", "HTTP", me.status_code)
    except Exception as exc:  # noqa: BLE001
        print("FAIL graph probe:", exc)

    print("--- ms-graph-mcp verify_token (full rules) ---")
    try:
        principal = verify_token(token, get_config().to_auth_config())
        print("OK", "email=", principal.email, "azp=", principal.azp)
        return 0
    except Exception as exc:  # noqa: BLE001
        print("FAIL", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
