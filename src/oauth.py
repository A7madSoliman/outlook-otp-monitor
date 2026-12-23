"""Microsoft OAuth2 token refresh, rotation persistence, and fast-fail setup."""

from __future__ import annotations

from typing import Any, Callable, Dict, List, Optional, Tuple

import requests

from src.fetchers import FALLBACK_ORDER, MODE_LABELS, try_mode_fetch
from src.parser import is_msa_email
from src.storage import extract_aadsts, log_debug, short_error

MODE_SCOPES = {
    "graph": "https://graph.microsoft.com/Mail.Read offline_access",
    "rest": "https://outlook.office.com/Mail.ReadWrite offline_access",
    "ews": "https://outlook.office.com/EWS.AccessAsUser.All offline_access",
    "imap": "https://outlook.office.com/IMAP.AccessAsUser.All offline_access",
    "pop3": "https://outlook.office.com/POP.AccessAsUser.All offline_access",
}

TOKEN_URLS = {"live": "https://login.live.com/oauth20_token.srf"}
ENDPOINTS_MSA = ("consumers", "common", "live")
ENDPOINTS_OTHER = ("common", "consumers", "live")

RotateCallback = Callable[[Dict[str, Any], Optional[str], str], None]


def token_url(endpoint: str) -> str:
    """Resolve endpoint identifier to its Microsoft OAuth2 token URL."""
    if endpoint in TOKEN_URLS:
        return TOKEN_URLS[endpoint]
    return f"https://login.microsoftonline.com/{endpoint}/oauth2/v2.0/token"


def is_auth_error(err: object) -> bool:
    """Return True if an error indicates expired or rejected authentication."""
    low = str(err or "").lower()
    return any(
        key in low
        for key in (
            "401",
            "403",
            "unauthorized",
            "forbidden",
            "invalid_grant",
            "invalid_client",
            "aadsts",
            "authenticate",
            "authentication",
            "xoauth",
            "login",
            "token",
            "auth",
        )
    )


def is_scope_error(err: object) -> bool:
    """Return True if an OAuth error indicates a scope mismatch or missing scope."""
    low = str(err or "").lower()
    return any(
        key in low
        for key in (
            "invalid_scope",
            "aadsts70011",
            "aadsts900144",
            "one or more scopes",
            "scopes requested",
            "parameter 'scope'",
            "scope is not valid",
            "scope",
        )
    )


def is_invalid_refresh_token_error(err: object) -> bool:
    """Return True if Microsoft explicitly rejected the refresh_token/assertion itself."""
    low = str(err or "").lower()
    if is_scope_error(low):
        return False
    if "refresh_token" in low and any(
        w in low for w in ("not valid", "invalid", "expired", "revoked", "malformed")
    ):
        return True
    if "assertion" in low and any(
        w in low for w in ("not valid", "invalid", "expired", "revoked", "malformed")
    ):
        return True
    return any(
        marker in low
        for marker in (
            "aadsts7000012",
            "aadsts70008",
            "aadsts700082",
            "aadsts700084",
            "aadsts50173",
            "provided grant is invalid",
            "grant is expired",
            "grant is invalid",
            "refresh token has expired",
            "refresh token is invalid",
            "token has been revoked",
            "token was revoked",
        )
    )


def is_fatal_auth_error(err: object) -> bool:
    """Return True if re-authenticating this account cannot recover without a new token."""
    low = str(err or "").lower()
    return any(
        key in low
        for key in (
            "invalid_grant",
            "invalid_client",
            "unauthorized_client",
            "interaction_required",
            "aadsts50173",
            "aadsts70000",
            "aadsts7000012",
            "aadsts70008",
            "aadsts700082",
            "aadsts700084",
            "aadsts70011",
            "aadsts90014",
            "aadsts50076",
            "aadsts50158",
            "refresh_token",
            "assertion",
            "not valid",
            "unauthorized or expired",
        )
    )


def is_network_error(err: object) -> bool:
    """Return True if an error looks like a connectivity/TLS/timeout failure."""
    low = str(err or "").lower()
    return any(
        key in low
        for key in (
            "ssl",
            "certificate",
            "timeout",
            "timed out",
            "connection",
            "proxy",
            "name resolution",
            "getaddrinfo",
            "max retries",
            "network",
            "unreachable",
        )
    )


def classify_error(err: object) -> str:
    """Classify an error into a short UI badge label."""
    if is_network_error(err):
        return "NET ERR"
    low = str(err or "").lower()
    if any(
        key in low
        for key in (
            "aadsts",
            "invalid_grant",
            "invalid_client",
            "refresh_token",
            "assertion",
            "unauthorized",
            "401",
            "403",
            "authenticate",
            "authentication",
            "xoauth",
            "login",
        )
    ):
        return "AUTH FAIL"
    return "FETCH FAIL"


def get_access_token(
    client_id: str,
    refresh_token: str,
    scope: Optional[str] = None,
    tenant: str = "common",
    log_ctx: Optional[str] = None,
) -> Tuple[Optional[str], str, Optional[str], Optional[str]]:
    """Exchange a refresh_token for an access_token against a Microsoft endpoint."""
    url = token_url(tenant)
    data = {
        "client_id": client_id,
        "refresh_token": refresh_token,
        "grant_type": "refresh_token",
    }
    if scope:
        data["scope"] = scope
    try:
        res = requests.post(url, data=data, timeout=20)
        try:
            payload = res.json()
        except Exception:
            payload = {}
        if payload.get("access_token"):
            new_rt = payload.get("refresh_token") or None
            log_debug(
                "token_ok",
                email=log_ctx,
                endpoint=tenant,
                scope_req=scope or "<none>",
                scope_resp=payload.get("scope", ""),
                rt_rotated=bool(new_rt and new_rt != refresh_token),
                expires_in=payload.get("expires_in"),
            )
            return (payload.get("access_token"), payload.get("scope", ""), None, new_rt)
        err = payload.get("error_description") or payload.get("error") or f"HTTP {res.status_code}"
        log_debug(
            "token_fail",
            email=log_ctx,
            endpoint=tenant,
            scope_req=scope or "<none>",
            http_status=res.status_code,
            error=payload.get("error"),
            aadsts=extract_aadsts(err),
            detail=short_error(err),
        )
        return (None, "", err, None)
    except Exception as exc:
        err = f"{type(exc).__name__}: {exc}"
        log_debug(
            "token_exception",
            email=log_ctx,
            endpoint=tenant,
            scope_req=scope or "<none>",
            error_type=type(exc).__name__,
            detail=short_error(err),
        )
        return (None, "", err, None)


def _refresh_token_exchange(
    acc: Dict[str, Any],
    scope: Optional[str],
    tenant: str,
    on_rotate: Optional[RotateCallback],
    log_ctx: str,
) -> Tuple[Optional[str], str, Optional[str]]:
    old_rt = acc.get("refresh_token")
    tok, scope_resp, err, new_rt = get_access_token(
        acc["client_id"], old_rt, scope, tenant, log_ctx=log_ctx
    )
    if new_rt and new_rt != old_rt:
        acc["refresh_token"] = new_rt
        log_debug(
            "refresh_token_rotated",
            email=log_ctx,
            old_len=len(old_rt or ""),
            new_len=len(new_rt),
        )
        if on_rotate:
            try:
                on_rotate(acc, old_rt, new_rt)
            except Exception as exc:
                log_debug(
                    "rotate_callback_failed",
                    email=log_ctx,
                    error_type=type(exc).__name__,
                )
    return (tok, scope_resp, err)


def refresh_account_token(
    acc: Dict[str, Any], on_rotate: Optional[RotateCallback] = None
) -> Tuple[Optional[str], Optional[str]]:
    """Refresh an active account's access token after a poll-time 401/auth error."""
    ctx = acc.get("email", "")
    endpoints_order = ENDPOINTS_MSA if is_msa_email(ctx) else ENDPOINTS_OTHER
    current = acc.get("tenant") or endpoints_order[0]
    endpoints = [current] + [ep for ep in endpoints_order if ep != current]
    mode = acc.get("mode")

    scopes: List[Optional[str]] = []
    if acc.get("scope"):
        scopes.append(acc["scope"])
    if mode in MODE_SCOPES and MODE_SCOPES[mode] not in scopes:
        scopes.append(MODE_SCOPES[mode])
    scopes.append(None)

    seen = set()
    last_err: Optional[str] = None
    dead_endpoints = set()

    for ep in endpoints:
        for sc in scopes:
            key = (sc, ep)
            if key in seen:
                continue
            seen.add(key)
            tok, _, err = _refresh_token_exchange(acc, sc, ep, on_rotate, ctx)
            if tok:
                acc["access_token"] = tok
                if sc:
                    acc["scope"] = sc
                acc["tenant"] = ep
                return (tok, None)
            last_err = err
            log_debug(
                "refresh_attempt_fail",
                email=ctx,
                endpoint=ep,
                scope_req=sc or "<none>",
                aadsts=extract_aadsts(err),
                detail=short_error(err),
            )
            if is_invalid_refresh_token_error(err):
                dead_endpoints.add(ep)
                break
        if len(dead_endpoints) == len(endpoints):
            break

    return (None, last_err)


def setup_account(
    acc: Dict[str, Any], on_rotate: Optional[RotateCallback] = None
) -> Tuple[bool, List[Dict[str, Any]], str]:
    """Authenticate an account and select the first working fetch protocol.

    Fast-fail optimization: if all 3 base endpoints (consumers, common, live)
    explicitly reject the refresh_token/assertion itself, abort immediately
    instead of issuing 15 redundant scope-fallback requests. Scope fallbacks
    run only when a base token was issued or when at least one base endpoint
    returned a scope-related error.
    """
    ctx = acc.get("email", "")
    endpoints = ENDPOINTS_MSA if is_msa_email(ctx) else ENDPOINTS_OTHER
    last_err: Optional[str] = None
    base_tok: Optional[str] = None
    base_scope = ""
    base_ep: Optional[str] = None
    base_errors: List[str] = []

    for ep in endpoints:
        tok, scope_resp, err = _refresh_token_exchange(acc, None, ep, on_rotate, ctx)
        if tok:
            base_tok = tok
            base_scope = scope_resp
            base_ep = ep
            break
        last_err = err
        base_errors.append(str(err or ""))
        log_debug(
            "endpoint_base_fail",
            email=ctx,
            endpoint=ep,
            aadsts=extract_aadsts(err),
            detail=short_error(err),
        )

    if base_tok:
        acc.update(
            {"access_token": base_tok, "scope": base_scope or None, "tenant": base_ep}
        )
        log_debug(
            "base_token_ok",
            email=ctx,
            endpoint=base_ep,
            scope=base_scope or "",
            scope_empty=not bool(base_scope),
        )
        for mode in FALLBACK_ORDER:
            msgs, err = try_mode_fetch(mode, acc, limit=5)
            if err is None:
                acc["mode"] = mode
                if not acc.get("scope"):
                    acc["scope"] = MODE_SCOPES[mode]
                log_debug("setup_ok", email=ctx, mode=mode, via="base-token", endpoint=base_ep)
                return (True, msgs or [], MODE_LABELS[mode])
            last_err = err
            log_debug("direct_fetch_fail", email=ctx, mode=mode, detail=short_error(err))
    else:
        all_dead_token = bool(base_errors) and all(
            is_invalid_refresh_token_error(e) for e in base_errors
        )
        all_network_err = bool(base_errors) and all(is_network_error(e) for e in base_errors)
        has_scope_err = any(is_scope_error(e) for e in base_errors)

        if all_dead_token or all_network_err or not has_scope_err:
            reason = (
                "invalid_refresh_token"
                if all_dead_token
                else ("network_error" if all_network_err else "non_scope_base_failure")
            )
            err_text = last_err or "Connection rejected"
            badge = classify_error(err_text)
            detail = short_error(err_text)
            log_debug(
                "setup_fast_fail",
                email=ctx,
                reason=reason,
                badge=badge,
                aadsts=extract_aadsts(err_text),
                detail=detail,
            )
            return (False, [], f"{badge}: {detail}")

    tried = set()
    for mode in FALLBACK_ORDER:
        sc = MODE_SCOPES[mode]
        for ep in endpoints:
            key = (sc, ep)
            if key in tried:
                continue
            tried.add(key)
            tok, _, err = _refresh_token_exchange(acc, sc, ep, on_rotate, ctx)
            if not tok:
                last_err = err
                log_debug(
                    "scope_token_fail",
                    email=ctx,
                    mode=mode,
                    endpoint=ep,
                    aadsts=extract_aadsts(err),
                    detail=short_error(err),
                )
                continue
            acc.update({"access_token": tok, "scope": sc, "tenant": ep})
            msgs, ferr = try_mode_fetch(mode, acc, limit=5)
            if ferr is None:
                acc["mode"] = mode
                log_debug(
                    "setup_ok", email=ctx, mode=mode, via="scope-fallback", endpoint=ep
                )
                return (True, msgs or [], MODE_LABELS[mode])
            last_err = ferr
            log_debug(
                "fallback_fetch_fail",
                email=ctx,
                mode=mode,
                endpoint=ep,
                detail=short_error(ferr),
            )

    err_text = last_err or "Connection rejected"
    badge = classify_error(err_text)
    detail = short_error(err_text)
    log_debug(
        "setup_failed",
        email=ctx,
        stage="all",
        badge=badge,
        aadsts=extract_aadsts(err_text),
        detail=detail,
    )
    return (False, [], f"{badge}: {detail}")
