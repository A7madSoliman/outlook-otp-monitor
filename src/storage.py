"""Storage, atomic file persistence, and redacted rotating debug logging."""

from __future__ import annotations

import os
import re
import sys
import threading
from datetime import datetime
from typing import Iterable, List, Optional

LOG_LOCK = threading.Lock()
LOG_MAX_BYTES = 1048576  # 1 MiB

_MSA_TOKEN_RE = re.compile(r"M\.[A-Za-z0-9._~!$*\-]{24,}")
_BEARER_RE = re.compile(r"(?i)bearer\s+[A-Za-z0-9._~+/=\-]{16,}")
_KV_SECRET_RE = re.compile(
    r"(?i)\b(refresh_token|access_token|password|passwd|pwd)\s*([:=])\s*([^\s&\"',;]+)"
)
_LONG_BLOB_RE = re.compile(r"\b[A-Za-z0-9_+/=\-]{80,}\b")
_AADSTS_RE = re.compile(r"AADSTS\d+")
_SENSITIVE_FIELD_KEYS = frozenset(
    {"password", "passwd", "pwd", "refresh_token", "access_token", "token", "secret"}
)


def get_app_dir() -> str:
    """Return the runtime application directory (next to the exe when frozen)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def redact_secrets(text: object) -> str:
    """Scrub refresh tokens, bearer tokens, passwords, and long opaque blobs."""
    s = str(text or "")
    s = _MSA_TOKEN_RE.sub("[REDACTED]", s)
    s = _BEARER_RE.sub("Bearer [REDACTED]", s)
    s = _KV_SECRET_RE.sub(r"\1\2[REDACTED]", s)
    s = _LONG_BLOB_RE.sub("[REDACTED]", s)
    return s


def extract_aadsts(text: object) -> Optional[str]:
    """Extract Microsoft AADSTS error code if present."""
    match = _AADSTS_RE.search(str(text or ""))
    return match.group(0) if match else None


def short_error(text: object, limit: int = 150) -> str:
    """Return a single-line, redacted summary of an error message."""
    s = str(text or "").strip()
    s = re.sub(r"(?i)\s*Trace ID:.*$", "", s)
    s = re.sub(r"(?i)\s*Correlation ID:.*$", "", s)
    s = s.splitlines()[0] if s else ""
    return redact_secrets(s)[:limit]


def log_debug(event: str, **fields: object) -> None:
    """Append a redacted diagnostic record to debug.log with 1 MiB rotation."""
    try:
        path = os.path.join(get_app_dir(), "debug.log")
        with LOG_LOCK:
            try:
                if os.path.exists(path) and os.path.getsize(path) > LOG_MAX_BYTES:
                    old_path = path + ".1"
                    if os.path.exists(old_path):
                        os.remove(old_path)
                    os.replace(path, old_path)
            except Exception:
                pass
            parts = [datetime.now().strftime("%Y-%m-%d %H:%M:%S"), str(event)]
            for key, value in fields.items():
                if value is None:
                    continue
                if key.lower() in _SENSITIVE_FIELD_KEYS:
                    parts.append(f"{key}=[REDACTED]")
                else:
                    parts.append(f"{key}={redact_secrets(value)}")
            line = " ".join(parts).replace("\r", " ").replace("\n", " ") + "\n"
            with open(path, "a", encoding="utf-8", errors="replace") as handle:
                handle.write(line)
    except Exception:
        pass


def read_text_file(path: str) -> str:
    """Read a UTF-8 text file safely, stripping any leading BOM."""
    with open(path, "r", encoding="utf-8-sig", errors="ignore") as handle:
        return handle.read()


def atomic_write_text(path: str, content: str) -> None:
    """Atomically write text to path via a sibling temporary file + os.replace."""
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    tmp_path = f"{path}.tmp"
    try:
        with open(tmp_path, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(content)
            handle.flush()
            try:
                os.fsync(handle.fileno())
            except OSError:
                pass
        os.replace(tmp_path, path)
    except Exception:
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except OSError:
            pass
        raise


def save_accounts_lines(
    path: str,
    lines: Iterable[str],
    lock: Optional[threading.Lock] = None,
) -> None:
    """Persist account lines atomically to disk."""
    lines_list = list(lines)
    body = "\n".join(lines_list)
    data = body + ("\n" if body else "")
    if lock is not None:
        with lock:
            atomic_write_text(path, data)
    else:
        atomic_write_text(path, data)


def persist_rotated_token(
    path: str,
    lines: List[str],
    line_no: Optional[int],
    old_rt: Optional[str],
    new_rt: Optional[str],
    lock: Optional[threading.Lock] = None,
) -> bool:
    """Replace old_rt with new_rt in lines and atomically rewrite path."""
    if not old_rt or not new_rt or old_rt == new_rt:
        return False

    def _apply() -> bool:
        target_idx: Optional[int] = None
        if isinstance(line_no, int) and 1 <= line_no <= len(lines):
            if old_rt in lines[line_no - 1]:
                target_idx = line_no - 1
        if target_idx is None:
            for idx, line in enumerate(lines):
                if old_rt in line:
                    target_idx = idx
                    break
        if target_idx is None:
            return False
        lines[target_idx] = lines[target_idx].replace(old_rt, new_rt, 1)
        body = "\n".join(lines)
        data = body + ("\n" if body else "")
        atomic_write_text(path, data)
        return True

    if lock is not None:
        with lock:
            return _apply()
    return _apply()
