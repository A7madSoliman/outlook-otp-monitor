"""Entry point for Outlook OTP & Link Monitor (GUI and --selftest CLI)."""

from __future__ import annotations

import os
import sys
from typing import List, Optional

from src.oauth import setup_account
from src.parser import parse_accounts_text_detailed
from src.storage import (
    atomic_write_text,
    get_app_dir,
    log_debug,
    persist_rotated_token,
    read_text_file,
    short_error,
)


def _safe_print(text: str) -> None:
    """Print to stdout if attached (safe in PyInstaller --windowed builds)."""
    if sys.stdout is None:
        return
    try:
        print(text)
    except Exception:
        pass


def run_selftest(path: Optional[str] = None) -> int:
    """Validate accounts from a file headlessly, persisting rotated tokens."""
    target = path or os.path.join(get_app_dir(), "accounts.txt")
    result_path = os.path.join(get_app_dir(), "selftest_result.txt")

    try:
        raw_text = read_text_file(target)
    except Exception as exc:
        msg = f"selftest error: cannot read {os.path.basename(target)} ({type(exc).__name__})"
        try:
            atomic_write_text(result_path, msg + "\n")
        except Exception:
            pass
        _safe_print(msg)
        log_debug(
            "selftest_read_failed",
            error_type=type(exc).__name__,
            detail=short_error(str(exc)),
        )
        return 2

    accounts, errors = parse_accounts_text_detailed(raw_text)
    file_lines: List[str] = raw_text.splitlines()

    def on_rotate(acc, old_rt, new_rt) -> None:
        try:
            saved = persist_rotated_token(
                target, file_lines, acc.get("_line_no"), old_rt, new_rt
            )
            log_debug(
                "refresh_token_persisted",
                email=acc.get("email"),
                saved=bool(saved),
                source="selftest",
            )
        except Exception as exc:
            log_debug(
                "accounts_save_failed",
                source="selftest",
                error_type=type(exc).__name__,
                detail=short_error(str(exc)),
            )

    lines_out: List[str] = []
    ok_count = 0

    for err in errors:
        lines_out.append(
            f"PARSE ERR | {err.get('preview', '')} | {err.get('reason', '')}"
        )

    for acc in accounts:
        ok, msgs, info = setup_account(acc, on_rotate=on_rotate)
        msg_count = len(msgs) if isinstance(msgs, list) else 0
        lines_out.append(
            f"{'OK' if ok else 'FAIL'} | {acc['email']} | {info} | "
            f"msgs={msg_count} | mode={acc.get('mode')} | tenant={acc.get('tenant')}"
        )
        if ok:
            ok_count += 1

    summary = (
        f"selftest file={os.path.basename(target)} "
        f"accounts={len(accounts)} errors={len(errors)} ok={ok_count}"
    )
    report = "\n".join([summary] + lines_out) + "\n"
    try:
        atomic_write_text(result_path, report)
    except Exception:
        pass
    _safe_print(report.rstrip("\n"))
    log_debug("selftest_done", accounts=len(accounts), errors=len(errors), ok=ok_count)
    return 0 if (accounts and ok_count == len(accounts) and not errors) else 1


def main(argv: Optional[List[str]] = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if "--selftest" in args:
        idx = args.index("--selftest")
        selftest_path: Optional[str] = None
        if len(args) > idx + 1 and not args[idx + 1].startswith("--"):
            selftest_path = args[idx + 1]
        return run_selftest(selftest_path)

    from src.ui import run_gui

    return run_gui()


if __name__ == "__main__":
    sys.exit(main())
