"""OTP code and verification link extraction."""

from __future__ import annotations

import html
import re
from typing import List, Optional, Tuple

_IGNORE_LINK_PATTERNS = (
    "w3.org",
    "schemas.microsoft",
    "privacy",
    "terms",
    "unsubscribe",
    "consumer-information",
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".css",
    ".ico",
    ".svg",
    "fonts.googleapis",
    "facebook.com",
    "twitter.com",
    "youtube.com",
    "instagram.com",
    "discord.gg",
)

_VERIFY_LINK_WORDS = (
    "confirm",
    "verify",
    "activate",
    "activation",
    "validation",
    "register",
    "auth",
    "login",
    "signin",
    "token",
    "magic",
    "code",
)

_STRONG_LINK_WORDS = (
    "confirm",
    "verify",
    "activate",
    "activation",
    "register/confirm",
    "token",
    "magic",
    "validation",
)

_CODE_SUBJECT_WORDS = (
    "code",
    "otp",
    "key",
    "pin",
    "guard",
    "security",
    "login",
    "device",
    "access",
    "كود",
    "رمز",
)

_BAD_OTP_WORDS = frozenset(
    {
        "CODE",
        "HERE",
        "YOUR",
        "EMAIL",
        "CLICK",
        "LINK",
        "LOGIN",
        "HELLO",
        "VERIFY",
        "CONFIRM",
        "ACCOUNT",
        "ACCESS",
        "ONLINE",
        "ALBION",
        "PLEASE",
        "BUTTON",
        "BELOW",
        "THANK",
        "THANKS",
        "REGARDS",
        "SUPPORT",
        "SECURITY",
        "DEVICE",
        "COMPLETE",
        "PROCESS",
        "REGISTER",
        "REGISTRATION",
        "WINDOWS",
        "PLAYER",
        "REQUEST",
        "PASSWORD",
        "RESET",
        "MICROSOFT",
        "OUTLOOK",
        "TEAM",
    }
)


def strip_html(raw_html: str) -> str:
    """Convert HTML email content into clean newline-separated plain text."""
    if not raw_html:
        return ""
    text = re.sub(r"(?is)<(script|style).*?>.*?</\1>", " ", raw_html)
    text = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</tr>|</li>", "\n", text)
    text = re.sub(r"(?s)<.*?>", " ", text)
    text = html.unescape(text)
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join(ln for ln in lines if ln)


def extract_clean_links(text: str) -> List[str]:
    """Extract and rank relevant verification links from raw email text/HTML."""
    decoded = html.unescape(text or "")
    raw_links = re.findall(r'https?://[^\s"\'<>()]+', decoded)
    scored: List[Tuple[int, str]] = []
    seen = set()

    for link in raw_links:
        link = link.rstrip(".,;:")
        low = link.lower()
        if any(bad in low for bad in _IGNORE_LINK_PATTERNS) or link in seen:
            continue
        seen.add(link)
        score = 0
        if any(word in low for word in _VERIFY_LINK_WORDS):
            score += 10
        if (
            "/cl0/" in low
            or "/ci0/" in low
            or "sendgrid" in low
            or "mandrill" in low
            or "%2f" in low
        ):
            score -= 5
        scored.append((score, link))

    scored.sort(key=lambda item: item[0], reverse=True)
    return [link for _, link in scored]


def extract_otp(subject: str, raw_body: str) -> Optional[str]:
    """Extract an OTP or security code from an email subject and body."""
    clean_text = strip_html(raw_body)
    footer_split = re.split(
        r"(?i)(?:copyright\s*©|all rights reserved|amtsgericht|register number|vat no|pappelallee)",
        clean_text,
        maxsplit=1,
    )[0]
    no_urls = re.sub(r"https?://\S+", " ", footer_split)
    no_urls = re.sub(r"\S+@\S+", " ", no_urls)
    no_urls = re.sub(r"\b\d{1,2}:\d{2}(?::\d{2})?\b", " ", no_urls)
    full_text = f"{subject}\n{no_urls}"

    match = re.search(
        r"(?is)(?:verification|security|login|sign[- ]?in|access|confirmation|one[- ]time|auth|otp|pin|passcode|key|code|كود|رمز|تحقق).{0,65}?[:\-\n\s]+(?-i:\b((?:(?!19\d\d\b|20\d\d\b)\d{4,8}|(?=[A-Z0-9]*\d)(?=[A-Z0-9]*[A-Z])[A-Z0-9]{5,10}(?:-[A-Z0-9]{3,5})?))\b)",
        full_text,
    )
    if match and match.group(1) not in _BAD_OTP_WORDS:
        return match.group(1)

    match = re.search(
        r"(?i)(?:code|key|otp|كود|رمز)[^.\n]{0,45}:\s*(?-i:\b([A-Z]{5,9})\b)",
        full_text,
    )
    if match and match.group(1) not in _BAD_OTP_WORDS:
        return match.group(1)

    for ln in no_urls.splitlines():
        ln = ln.strip()
        if re.fullmatch(r"\d{4,8}", ln):
            if len(ln) != 4 or (not ln.startswith("19") and not ln.startswith("20")):
                return ln
        if not re.fullmatch(r"[A-Z0-9]{5,10}", ln):
            continue
        if ln in _BAD_OTP_WORDS:
            continue
        if not any(ch.isdigit() for ch in ln):
            continue
        if not any(ch.isalpha() for ch in ln):
            continue
        return ln

    return None


def pick_auto_copy(
    subject: str, otp: Optional[str], links: List[str]
) -> Tuple[Optional[str], Optional[str]]:
    """Select the highest-priority item (OTP code or verification link) to copy."""
    subj_low = (subject or "").lower()
    is_code_subject = any(word in subj_low for word in _CODE_SUBJECT_WORDS)
    best_link = links[0] if links else None
    has_strong_link = bool(
        best_link and any(word in best_link.lower() for word in _STRONG_LINK_WORDS)
    )
    if otp and (is_code_subject or not has_strong_link):
        return ("OTP Code", otp)
    if has_strong_link:
        return ("Verification Link", best_link)
    if otp:
        return ("OTP Code", otp)
    return (None, None)
