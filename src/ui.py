"""Classic native Tkinter/ttk UI for Outlook OTP & Link Monitor."""

from __future__ import annotations

import os
import subprocess
import threading
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, ttk
from typing import Any, Callable, Dict, List, Optional

from src.extractor import extract_clean_links, extract_otp, pick_auto_copy
from src.fetchers import FETCHERS
from src.oauth import (
    classify_error,
    is_auth_error,
    is_fatal_auth_error,
    refresh_account_token,
    setup_account,
)
from src.parser import parse_accounts_text_detailed
from src.storage import (
    extract_aadsts,
    get_app_dir,
    log_debug,
    persist_rotated_token,
    read_text_file,
    save_accounts_lines,
    short_error,
)

try:
    import winsound
except ImportError:
    winsound = None

CHECK_INTERVAL = 5
MAX_FEED_ROWS = 200


def copy_to_clipboard(text: str, widget: Optional[tk.Misc] = None) -> bool:
    """Copy text to the OS clipboard (Windows clip.exe with Tk fallback)."""
    if not text:
        return False
    if os.name == "nt":
        try:
            subprocess.run(
                ["clip"],
                input=text.encode("utf-8"),
                check=True,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
            return True
        except Exception:
            pass
    if widget is not None:
        try:
            widget.clipboard_clear()
            widget.clipboard_append(text)
            widget.update_idletasks()
            return True
        except Exception:
            return False
    return False


def play_alert() -> None:
    """Play a short notification beep on Windows."""
    if winsound is not None:
        try:
            winsound.Beep(1000, 180)
        except Exception:
            pass


class OutlookMonitorApp:
    """Lightweight classic-style desktop monitor using stdlib tkinter + ttk."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Outlook OTP & Link Monitor")
        self.root.geometry("820x520")
        self.root.minsize(700, 440)

        self._apply_native_theme()

        self.is_running = False
        self._closing = False
        self.stop_event = threading.Event()
        self.run_id = 0
        self.default_file = os.path.join(get_app_dir(), "accounts.txt")
        self.accounts_lock = threading.Lock()
        self._saved_lines: List[str] = []
        self._status_items: Dict[str, str] = {}
        self._feed_values: Dict[str, str] = {}

        self.auto_copy_var = tk.BooleanVar(value=True)
        self.sound_var = tk.BooleanVar(value=True)
        self.only_important_var = tk.BooleanVar(value=True)
        self.show_initial_var = tk.BooleanVar(value=False)

        self._build_layout()
        self._auto_load_default_file()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _apply_native_theme(self) -> None:
        style = ttk.Style(self.root)
        themes = style.theme_names()
        if "vista" in themes:
            style.theme_use("vista")
        elif "clam" in themes:
            style.theme_use("clam")

    def _build_layout(self) -> None:
        self.paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        self.paned.pack(fill=tk.BOTH, expand=True, padx=6, pady=(6, 2))

        left = ttk.Frame(self.paned, padding=(0, 0, 4, 0))
        right = ttk.Frame(self.paned, padding=(4, 0, 0, 0))
        self.paned.add(left, weight=2)
        self.paned.add(right, weight=3)

        self._build_left_pane(left)
        self._build_right_pane(right)

        self.status_var = tk.StringVar(value="Idle — Paste accounts and click Start")
        status_bar = ttk.Label(
            self.root,
            textvariable=self.status_var,
            relief=tk.SUNKEN,
            anchor=tk.W,
            padding=(6, 3),
        )
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def _build_left_pane(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=3)
        parent.rowconfigure(5, weight=2)

        ttk.Label(parent, text="Accounts (one per line):").grid(
            row=0, column=0, sticky="w", pady=(0, 2)
        )

        text_frame = ttk.Frame(parent)
        text_frame.grid(row=1, column=0, sticky="nsew", pady=(0, 6))
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)

        self.accounts_box = tk.Text(
            text_frame,
            height=9,
            width=34,
            wrap=tk.NONE,
            font=("Consolas", 9),
            undo=True,
        )
        acc_vscroll = ttk.Scrollbar(
            text_frame, orient=tk.VERTICAL, command=self.accounts_box.yview
        )
        acc_hscroll = ttk.Scrollbar(
            text_frame, orient=tk.HORIZONTAL, command=self.accounts_box.xview
        )
        self.accounts_box.configure(
            yscrollcommand=acc_vscroll.set, xscrollcommand=acc_hscroll.set
        )
        self.accounts_box.grid(row=0, column=0, sticky="nsew")
        acc_vscroll.grid(row=0, column=1, sticky="ns")
        acc_hscroll.grid(row=1, column=0, sticky="ew")

        btn_row = ttk.Frame(parent)
        btn_row.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        for col in range(4):
            btn_row.columnconfigure(col, weight=1)

        ttk.Button(btn_row, text="Load", command=self._load_file_dialog).grid(
            row=0, column=0, sticky="ew", padx=(0, 3)
        )
        ttk.Button(btn_row, text="Save", command=self._save_default_file).grid(
            row=0, column=1, sticky="ew", padx=3
        )
        ttk.Button(btn_row, text="Clear", command=self._clear_accounts).grid(
            row=0, column=2, sticky="ew", padx=3
        )
        self.start_btn = ttk.Button(
            btn_row, text="Start", command=self._toggle_monitoring
        )
        self.start_btn.grid(row=0, column=3, sticky="ew", padx=(3, 0))

        toggles = ttk.Frame(parent)
        toggles.grid(row=3, column=0, sticky="ew", pady=(0, 6))
        toggles.columnconfigure(0, weight=1)
        toggles.columnconfigure(1, weight=1)

        ttk.Checkbutton(toggles, text="Auto-Copy", variable=self.auto_copy_var).grid(
            row=0, column=0, sticky="w", padx=(0, 6), pady=1
        )
        ttk.Checkbutton(toggles, text="Sound Alert", variable=self.sound_var).grid(
            row=0, column=1, sticky="w", pady=1
        )
        ttk.Checkbutton(
            toggles, text="OTP & Links Only", variable=self.only_important_var
        ).grid(row=1, column=0, sticky="w", padx=(0, 6), pady=1)
        ttk.Checkbutton(
            toggles, text="Latest on Start", variable=self.show_initial_var
        ).grid(row=1, column=1, sticky="w", pady=1)

        ttk.Label(parent, text="Account Status:").grid(
            row=4, column=0, sticky="w", pady=(0, 2)
        )

        status_frame = ttk.Frame(parent)
        status_frame.grid(row=5, column=0, sticky="nsew")
        status_frame.columnconfigure(0, weight=1)
        status_frame.rowconfigure(0, weight=1)

        self.status_tree = ttk.Treeview(
            status_frame,
            columns=("account", "status"),
            show="headings",
            selectmode="browse",
            height=6,
        )
        self.status_tree.heading("account", text="Account", anchor=tk.W)
        self.status_tree.heading("status", text="Status", anchor=tk.W)
        self.status_tree.column("account", width=155, minwidth=90, stretch=True)
        self.status_tree.column("status", width=120, minwidth=80, stretch=False)
        self.status_tree.tag_configure("ok", foreground="#15803D")
        self.status_tree.tag_configure("err", foreground="#B91C1C")

        st_vscroll = ttk.Scrollbar(
            status_frame, orient=tk.VERTICAL, command=self.status_tree.yview
        )
        self.status_tree.configure(yscrollcommand=st_vscroll.set)
        self.status_tree.grid(row=0, column=0, sticky="nsew")
        st_vscroll.grid(row=0, column=1, sticky="ns")

    def _build_right_pane(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(parent)
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        toolbar.columnconfigure(0, weight=1)

        ttk.Label(toolbar, text="Live Feed (double-click to copy):").grid(
            row=0, column=0, sticky="w"
        )
        ttk.Button(toolbar, text="Copy Selected", command=self._copy_selected_feed).grid(
            row=0, column=1, padx=(6, 4)
        )
        ttk.Button(toolbar, text="Clear Feed", command=self._clear_feed).grid(
            row=0, column=2
        )

        feed_frame = ttk.Frame(parent)
        feed_frame.grid(row=1, column=0, sticky="nsew")
        feed_frame.columnconfigure(0, weight=1)
        feed_frame.rowconfigure(0, weight=1)

        self.feed_tree = ttk.Treeview(
            feed_frame,
            columns=("time", "account", "value", "subject"),
            show="headings",
            selectmode="browse",
        )
        self.feed_tree.heading("time", text="Time", anchor=tk.W)
        self.feed_tree.heading("account", text="Account", anchor=tk.W)
        self.feed_tree.heading("value", text="OTP / Link", anchor=tk.W)
        self.feed_tree.heading("subject", text="Subject", anchor=tk.W)

        self.feed_tree.column("time", width=66, minwidth=58, stretch=False)
        self.feed_tree.column("account", width=140, minwidth=95, stretch=False)
        self.feed_tree.column("value", width=145, minwidth=90, stretch=True)
        self.feed_tree.column("subject", width=155, minwidth=100, stretch=True)

        self.feed_tree.bind("<Double-1>", lambda _evt: self._copy_selected_feed())
        self.feed_tree.bind("<Control-c>", lambda _evt: self._copy_selected_feed())

        feed_vscroll = ttk.Scrollbar(
            feed_frame, orient=tk.VERTICAL, command=self.feed_tree.yview
        )
        feed_hscroll = ttk.Scrollbar(
            feed_frame, orient=tk.HORIZONTAL, command=self.feed_tree.xview
        )
        self.feed_tree.configure(
            yscrollcommand=feed_vscroll.set, xscrollcommand=feed_hscroll.set
        )
        self.feed_tree.grid(row=0, column=0, sticky="nsew")
        feed_vscroll.grid(row=0, column=1, sticky="ns")
        feed_hscroll.grid(row=1, column=0, sticky="ew")

    def _ui_call(self, fn: Callable[[], None]) -> None:
        """Schedule a UI update safely on the Tk main loop."""
        if self._closing:
            return
        try:
            self.root.after(0, fn)
        except Exception:
            pass

    def _set_status(self, text: str) -> None:
        if not self._closing:
            self.status_var.set(text)

    def _clear_accounts(self) -> None:
        self.accounts_box.delete("1.0", tk.END)

    def _auto_load_default_file(self) -> None:
        if not os.path.exists(self.default_file):
            return
        try:
            content = read_text_file(self.default_file).strip()
            if content:
                self.accounts_box.insert("1.0", content)
                self._set_status("Loaded accounts.txt")
        except Exception as exc:
            log_debug(
                "accounts_autoload_failed",
                error_type=type(exc).__name__,
                detail=short_error(str(exc)),
            )

    def _load_file_dialog(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Accounts File",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")],
        )
        if not path:
            return
        try:
            content = read_text_file(path).strip()
            self.accounts_box.delete("1.0", tk.END)
            self.accounts_box.insert("1.0", content)
            self._set_status(f"Loaded accounts from {os.path.basename(path)}")
        except Exception as exc:
            self._set_status(f"Failed to load file: {exc}")

    def _save_default_file(self) -> None:
        content = self.accounts_box.get("1.0", tk.END).strip()
        lines = content.splitlines()
        try:
            with self.accounts_lock:
                self._saved_lines = list(lines)
            save_accounts_lines(self.default_file, lines, lock=self.accounts_lock)
            self._set_status("Saved to accounts.txt")
            log_debug("accounts_saved", source="ui", lines=len(lines))
        except Exception as exc:
            log_debug(
                "accounts_save_failed",
                source="ui",
                error_type=type(exc).__name__,
                detail=short_error(str(exc)),
            )
            self._set_status(f"Save failed: {exc}")

    def _apply_rotated_refresh_token(
        self, acc: Dict[str, Any], old_rt: Optional[str], new_rt: str
    ) -> None:
        if not old_rt or not new_rt or old_rt == new_rt:
            return
        saved = False
        try:
            saved = persist_rotated_token(
                self.default_file,
                self._saved_lines,
                acc.get("_line_no"),
                old_rt,
                new_rt,
                lock=self.accounts_lock,
            )
        except Exception as exc:
            log_debug(
                "accounts_save_failed",
                source="rotation",
                email=acc.get("email"),
                error_type=type(exc).__name__,
                detail=short_error(str(exc)),
            )
        log_debug("refresh_token_persisted", email=acc.get("email"), saved=bool(saved))
        self._ui_call(lambda o=old_rt, n=new_rt: self._replace_rt_in_accounts_box(o, n))

    def _replace_rt_in_accounts_box(self, old_rt: str, new_rt: str) -> None:
        if self._closing:
            return
        try:
            content = self.accounts_box.get("1.0", tk.END)
            if old_rt and new_rt and old_rt in content:
                pos = content.find(old_rt)
                start = f"1.0+{pos}c"
                end = f"1.0+{pos + len(old_rt)}c"
                self.accounts_box.delete(start, end)
                self.accounts_box.insert(start, new_rt)
        except Exception as exc:
            log_debug("ui_box_update_failed", error_type=type(exc).__name__)

    def _clear_status_list(self) -> None:
        for item in self.status_tree.get_children():
            self.status_tree.delete(item)
        self._status_items.clear()

    def _upsert_account_status(self, account_label: str, ok: bool, info: str) -> None:
        if self._closing:
            return
        if ok:
            status_text = str(info or "OK")
        else:
            raw = str(info or "FAIL")
            if ": " in raw:
                badge, detail = raw.split(": ", 1)
                status_text = f"{badge}: {short_error(detail, 42)}"
            else:
                status_text = short_error(raw, 48)

        key = account_label.lower()
        tag = ("ok",) if ok else ("err",)
        existing = self._status_items.get(key)
        if existing and self.status_tree.exists(existing):
            self.status_tree.item(existing, values=(account_label, status_text), tags=tag)
        else:
            iid = self.status_tree.insert(
                "", tk.END, values=(account_label, status_text), tags=tag
            )
            self._status_items[key] = iid

    def _clear_feed(self) -> None:
        for item in self.feed_tree.get_children():
            self.feed_tree.delete(item)
        self._feed_values.clear()
        self._set_status("Feed cleared")

    def _copy_selected_feed(self) -> None:
        selected = self.feed_tree.selection()
        if not selected:
            self._set_status("Select a row in the feed to copy")
            return
        iid = selected[0]
        value = self._feed_values.get(iid)
        if not value:
            vals = self.feed_tree.item(iid, "values")
            value = vals[2] if len(vals) > 2 else ""
        if value and copy_to_clipboard(value, widget=self.root):
            preview = value if len(value) <= 48 else value[:45] + "..."
            self._set_status(f"Copied to clipboard: {preview}")
        else:
            self._set_status("Nothing copyable in selected row")

    def _add_feed_row(
        self,
        acc_email: str,
        msg: Dict[str, Any],
        extracted_value: Optional[str],
        auto_copied_label: Optional[str],
    ) -> None:
        if self._closing:
            return
        now_str = datetime.now().strftime("%H:%M:%S")
        display_val = extracted_value or "(no OTP/link)"
        subject = (msg.get("subject") or "(No Subject)").strip()

        iid = self.feed_tree.insert(
            "", 0, values=(now_str, acc_email, display_val, subject)
        )
        self._feed_values[iid] = extracted_value or subject

        children = self.feed_tree.get_children()
        if len(children) > MAX_FEED_ROWS:
            for old_iid in children[MAX_FEED_ROWS:]:
                self.feed_tree.delete(old_iid)
                self._feed_values.pop(old_iid, None)

        if auto_copied_label:
            self._set_status(
                f"Auto-copied {auto_copied_label} from {acc_email} — press Ctrl+V"
            )

    def _toggle_monitoring(self) -> None:
        if self.is_running:
            self._stop_monitoring()
        else:
            self._start_monitoring()

    def _start_monitoring(self) -> None:
        raw_text = self.accounts_box.get("1.0", tk.END).strip()
        accounts, parse_errors = parse_accounts_text_detailed(raw_text)
        self._clear_status_list()

        for err_info in parse_errors:
            preview = err_info.get("preview") or "account"
            reason = err_info.get("reason") or "invalid line"
            self._upsert_account_status(preview, False, f"PARSE ERR: {reason}")

        if not accounts:
            self._set_status("No valid accounts found — check format and refresh tokens")
            return

        lines = raw_text.splitlines()
        with self.accounts_lock:
            self._saved_lines = list(lines)
        try:
            save_accounts_lines(self.default_file, lines, lock=self.accounts_lock)
            log_debug(
                "accounts_saved",
                source="start",
                lines=len(lines),
                accounts=len(accounts),
                parse_errors=len(parse_errors),
            )
        except Exception as exc:
            log_debug(
                "accounts_save_failed",
                source="start",
                error_type=type(exc).__name__,
                detail=short_error(str(exc)),
            )

        self.is_running = True
        self.stop_event.clear()
        self.run_id += 1
        current_run = self.run_id
        self.start_btn.configure(text="Stop")
        self._set_status(f"Connecting {len(accounts)} account(s)...")
        log_debug(
            "monitoring_started",
            accounts=len(accounts),
            parse_errors=len(parse_errors),
        )
        threading.Thread(
            target=self._monitor_worker,
            args=(accounts, current_run),
            daemon=True,
        ).start()

    def _stop_monitoring(self) -> None:
        self.is_running = False
        self.stop_event.set()
        if not self._closing:
            self.start_btn.configure(text="Start")
            self._set_status("Stopped")

    def _monitor_worker(self, accounts: List[Dict[str, Any]], run_id: int) -> None:
        active_accounts: List[Dict[str, Any]] = []
        for acc in accounts:
            if self.stop_event.is_set() or run_id != self.run_id:
                return
            ok, initial_msgs, info = setup_account(
                acc, on_rotate=self._apply_rotated_refresh_token
            )
            if self.stop_event.is_set() or run_id != self.run_id:
                return
            self._ui_call(
                lambda e=acc["email"], o=ok, i=info: run_id == self.run_id
                and self._upsert_account_status(e, o, i)
            )
            if not ok:
                continue
            active_accounts.append(acc)
            for msg in initial_msgs:
                acc["seen_ids"].add(msg["id"])

            if not initial_msgs or not self.show_initial_var.get():
                continue

            chosen: Optional[Dict[str, Any]] = None
            chosen_val: Optional[str] = None
            if self.only_important_var.get():
                for msg in initial_msgs:
                    links = extract_clean_links(msg["raw_body"])
                    otp = extract_otp(msg["subject"], msg["raw_body"])
                    _, val = pick_auto_copy(msg["subject"], otp, links)
                    if val:
                        chosen = msg
                        chosen_val = val
                        break
            else:
                chosen = initial_msgs[0]
                links = extract_clean_links(chosen["raw_body"])
                otp = extract_otp(chosen["subject"], chosen["raw_body"])
                _, chosen_val = pick_auto_copy(chosen["subject"], otp, links)

            if chosen:
                self._ui_call(
                    lambda e=acc["email"], m=chosen, v=chosen_val: run_id == self.run_id
                    and self._add_feed_row(e, m, v, None)
                )

        if not active_accounts:
            self._ui_call(lambda: self._on_all_failed(run_id))
            return

        self._ui_call(
            lambda n=len(active_accounts): run_id == self.run_id
            and self._set_status(
                f"Monitoring {n} active account(s) — checking every {CHECK_INTERVAL}s"
            )
        )

        error_state: Dict[str, str] = {}
        while not self.stop_event.is_set():
            if run_id != self.run_id:
                return
            for acc in active_accounts:
                if self.stop_event.is_set() or run_id != self.run_id:
                    return
                if acc.get("_auth_dead"):
                    continue

                fetch_fn = FETCHERS[acc["mode"]]
                msgs, err = fetch_fn(acc, 3)
                if err is not None and is_auth_error(err):
                    log_debug(
                        "poll_auth_error",
                        email=acc["email"],
                        mode=acc.get("mode"),
                        aadsts=extract_aadsts(err),
                        detail=short_error(err),
                    )
                    new_tok, refresh_err = refresh_account_token(
                        acc, on_rotate=self._apply_rotated_refresh_token
                    )
                    if new_tok:
                        msgs, err = fetch_fn(acc, 3)
                    else:
                        err = refresh_err or err
                        if is_fatal_auth_error(err):
                            acc["_auth_dead"] = True
                            log_debug(
                                "account_auth_dead",
                                email=acc["email"],
                                mode=acc.get("mode"),
                                aadsts=extract_aadsts(err),
                                detail=short_error(err),
                            )
                            self._ui_call(
                                lambda e=acc["email"], i=f"AUTH FAIL: {short_error(err)}": (
                                    run_id == self.run_id
                                    and self._upsert_account_status(e, False, i)
                                )
                            )

                if err is not None:
                    if error_state.get(acc["email"]) != err:
                        error_state[acc["email"]] = err
                        log_debug(
                            "poll_error",
                            email=acc["email"],
                            mode=acc.get("mode"),
                            badge=classify_error(err),
                            detail=short_error(err),
                        )
                    continue

                error_state.pop(acc["email"], None)
                if not msgs:
                    continue

                for msg in reversed(msgs):
                    if msg["id"] in acc["seen_ids"]:
                        continue
                    acc["seen_ids"].add(msg["id"])
                    links = extract_clean_links(msg["raw_body"])
                    otp = extract_otp(msg["subject"], msg["raw_body"])
                    item_type, value = pick_auto_copy(msg["subject"], otp, links)
                    if self.only_important_var.get() and not value:
                        continue
                    auto_label: Optional[str] = None
                    if value:
                        if self.sound_var.get():
                            play_alert()
                        if self.auto_copy_var.get() and copy_to_clipboard(value):
                            auto_label = item_type
                    self._ui_call(
                        lambda e=acc["email"], m=msg, v=value, al=auto_label: (
                            run_id == self.run_id and self._add_feed_row(e, m, v, al)
                        )
                    )

            self.stop_event.wait(CHECK_INTERVAL)

    def _on_all_failed(self, run_id: int) -> None:
        if run_id != self.run_id or self._closing:
            return
        self._stop_monitoring()
        self._set_status("All accounts failed to connect — check tokens in debug.log")

    def _on_close(self) -> None:
        self._closing = True
        self.stop_event.set()
        self.root.destroy()


def run_gui() -> int:
    """Launch the Tkinter GUI event loop."""
    root = tk.Tk()
    OutlookMonitorApp(root)
    root.mainloop()
    return 0
