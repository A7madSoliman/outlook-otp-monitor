"""Account line parser with strict 4/5-part colon format and legacy fallback."""

from __future__ import annotations

import re
from typing import Any, Dict, List, Optional, Tuple

from src.storage import log_debug

DEFAULT_CLIENT_ID = "9e5f94bc-e8a4-4e73-b8be-63364c29d753"

EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")
UUID_RE = re.compile(
    r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$"
)
MS_DOMAINS = ("@outlook.", "@hotmail.", "@live.", "@msn.")


def is_msa_email(addr: str) -> bool:
    """Return True if the address belongs to a Microsoft consumer domain."""
    low = (addr or "").lower()
    return any(domain in low for domain in MS_DOMAINS)


def _make_account(
    email_part: str,
    refresh_token: str,
    client_id: Optional[str],
    extra_email: Optional[str],
    line_no: Optional[int],
    all_emails: Optional[List[str]] = None,
) -> Dict[str, Any]:
    emails = (
        list(all_emails)
        if all_emails
        else [e for e in (email_part, extra_email) if e and EMAIL_RE.match(e)]
    )
    main_email = next((e for e in emails if is_msa_email(e)), emails[0])
    return {
        "email": main_email,
        "refresh_token": refresh_token,
        "client_id": client_id or DEFAULT_CLIENT_ID,
        "access_token": None,
        "scope": None,
        "tenant": "common",
        "rest_base": "https://outlook.office.com",
        "imap_host": "outlook.office365.com",
        "mode": None,
        "seen_ids": set(),
        "_line_no": line_no,
    }


def parse_account_line_detail(
    line: str, line_no: Optional[int] = None
) -> Tuple[str, Optional[Dict[str, Any]]]:
    """Parse one account line and return ('skip'|'ok'|'error', payload)."""
    raw_line = (line or "").lstrip("\ufeff").strip()
    if not raw_line or raw_line.startswith("#"):
        return ("skip", None)

    if ":" in raw_line:
        colon_parts = [p.strip() for p in raw_line.split(":")]
        if len(colon_parts) in (4, 5):
            email_part, rt_part, id_part = colon_parts[0], colon_parts[2], colon_parts[3]
            extra_part = colon_parts[4] if len(colon_parts) == 5 else None
            if (
                EMAIL_RE.match(email_part)
                and rt_part
                and not EMAIL_RE.match(rt_part)
                and not UUID_RE.match(rt_part)
            ):
                if UUID_RE.match(id_part):
                    return (
                        "ok",
                        _make_account(email_part, rt_part, id_part, extra_part, line_no),
                    )
                if EMAIL_RE.match(id_part) and extra_part is None:
                    return (
                        "ok",
                        _make_account(email_part, rt_part, None, id_part, line_no),
                    )
                reason = "client_id is not a valid UUID"
                preview = email_part
                log_debug("parse_error", line=line_no, reason=reason, preview=preview)
                return ("error", {"reason": reason, "preview": preview, "line_no": line_no})

    parts = [p.strip() for p in re.split(r"----|[|;:\t]+|\s{2,}", raw_line) if p.strip()]
    if len(parts) < 2:
        reason = "unrecognized account format"
        preview = f"line {line_no}" if line_no else "account line"
        log_debug("parse_error", line=line_no, reason=reason, preview=preview)
        return ("error", {"reason": reason, "preview": preview, "line_no": line_no})

    emails: List[str] = []
    client_id: Optional[str] = None
    refresh_token: Optional[str] = None
    for part in parts:
        if EMAIL_RE.match(part):
            emails.append(part)
        elif UUID_RE.match(part) and not client_id:
            client_id = part

    for part in parts:
        if EMAIL_RE.match(part) or UUID_RE.match(part):
            continue
        if part.startswith("M."):
            refresh_token = part
            break

    if not refresh_token:
        for part in parts:
            if len(part) >= 60 and not EMAIL_RE.match(part) and not UUID_RE.match(part):
                refresh_token = part
                break

    preview = emails[0] if emails else (f"line {line_no}" if line_no else "account line")
    if not emails:
        reason = "no email address found"
    elif not refresh_token:
        reason = "no refresh token found"
    else:
        reason = None

    if reason:
        log_debug("parse_error", line=line_no, reason=reason, preview=preview)
        return ("error", {"reason": reason, "preview": preview, "line_no": line_no})

    return (
        "ok",
        _make_account(emails[0], refresh_token, client_id, None, line_no, all_emails=emails),
    )


def parse_account_line(line: str) -> Optional[Dict[str, Any]]:
    """Parse one account line, returning the account dict or None."""
    status, value = parse_account_line_detail(line)
    return value if status == "ok" else None


def parse_accounts_text_detailed(
    raw_text: str,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Parse multiline account text into (valid_accounts, parse_errors)."""
    accounts: List[Dict[str, Any]] = []
    errors: List[Dict[str, Any]] = []
    seen = set()

    for idx, line in enumerate((raw_text or "").splitlines(), 1):
        status, value = parse_account_line_detail(line, idx)
        if status == "ok" and value:
            key = value["email"].lower()
            if key in seen:
                log_debug("parse_duplicate", line=idx, email=value["email"])
                continue
            seen.add(key)
            accounts.append(value)
        elif status == "error" and value:
            errors.append(value)

    return (accounts, errors)


def parse_accounts_text(raw_text: str) -> List[Dict[str, Any]]:
    """Parse multiline account text and return only valid accounts."""
    accounts, _ = parse_accounts_text_detailed(raw_text)
    return accounts
