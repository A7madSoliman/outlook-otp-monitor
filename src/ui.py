"""Modern flat Tkinter/ttk UI with Dark & Light themes for Outlook OTP & Link Monitor."""

from __future__ import annotations

import ctypes
import json
import os
import subprocess
import sys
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
    atomic_write_text,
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
DEFAULT_THEME = "dark"
SETTINGS_FILENAME = "ui_settings.json"

FONT_TITLE = ("Segoe UI", 11, "bold")
FONT_SECTION = ("Segoe UI", 9, "bold")
FONT_BODY = ("Segoe UI", 9)
FONT_BUTTON = ("Segoe UI", 9)
FONT_PRIMARY_BUTTON = ("Segoe UI", 9, "bold")
FONT_STATUS = ("Segoe UI", 9)
FONT_MONO = ("Consolas", 9)

THEMES: Dict[str, Dict[str, str]] = {
    "dark": {
        "bg": "#0F172A",
        "surface": "#1E293B",
        "surface_alt": "#263449",
        "surface_hover": "#334155",
        "surface_pressed": "#1E293B",
        "input_bg": "#0F172A",
        "header_bg": "#162032",
        "row_even": "#1E293B",
        "row_odd": "#182334",
        "border": "#334155",
        "border_strong": "#475569",
        "text": "#F8FAFC",
        "text_muted": "#94A3B8",
        "accent": "#3B82F6",
        "accent_hover": "#2563EB",
        "accent_pressed": "#1D4ED8",
        "on_accent": "#FFFFFF",
        "danger_bg": "#4C1D24",
        "danger_hover": "#64242D",
        "danger_pressed": "#3B151B",
        "danger_border": "#991B1B",
        "danger_fg": "#FECACA",
        "selection_bg": "#2563EB",
        "selection_fg": "#FFFFFF",
        "scroll_thumb": "#334155",
        "scroll_thumb_hover": "#475569",
        "tag_ok": "#4ADE80",
        "tag_err": "#F87171",
        "tag_warn": "#FBBF24",
        "status_idle": "#64748B",
        "status_running": "#22C55E",
    },
    "light": {
        "bg": "#F8FAFC",
        "surface": "#FFFFFF",
        "surface_alt": "#F1F5F9",
        "surface_hover": "#E2E8F0",
        "surface_pressed": "#CBD5E1",
        "input_bg": "#FFFFFF",
        "header_bg": "#F1F5F9",
        "row_even": "#FFFFFF",
        "row_odd": "#F8FAFC",
        "border": "#CBD5E1",
        "border_strong": "#94A3B8",
        "text": "#0F172A",
        "text_muted": "#475569",
        "accent": "#2563EB",
        "accent_hover": "#1D4ED8",
        "accent_pressed": "#1E40AF",
        "on_accent": "#FFFFFF",
        "danger_bg": "#FEE2E2",
        "danger_hover": "#FECACA",
        "danger_pressed": "#FCA5A5",
        "danger_border": "#F87171",
        "danger_fg": "#B91C1C",
        "selection_bg": "#2563EB",
        "selection_fg": "#FFFFFF",
        "scroll_thumb": "#CBD5E1",
        "scroll_thumb_hover": "#94A3B8",
        "tag_ok": "#15803D",
        "tag_err": "#DC2626",
        "tag_warn": "#B45309",
        "status_idle": "#94A3B8",
        "status_running": "#16A34A",
    },
}


def get_settings_path() -> str:
    """Return the path to ui_settings.json next to the application."""
    return os.path.join(get_app_dir(), SETTINGS_FILENAME)


def load_ui_theme(settings_path: Optional[str] = None) -> str:
    """Load persisted theme ('dark' or 'light'), defaulting to 'dark'."""
    path = settings_path or get_settings_path()
    try:
        if not os.path.exists(path):
            return DEFAULT_THEME
        raw = read_text_file(path)
        data = json.loads(raw)
        if isinstance(data, dict):
            theme = str(data.get("theme", "")).strip().lower()
            if theme in THEMES:
                return theme
    except Exception as exc:
        log_debug(
            "ui_settings_load_failed",
            error_type=type(exc).__name__,
            detail=short_error(str(exc)),
        )
    return DEFAULT_THEME


def save_ui_theme(theme: str, settings_path: Optional[str] = None) -> None:
    """Persist selected theme ('dark' or 'light') atomically to ui_settings.json."""
    normalized = theme if theme in THEMES else DEFAULT_THEME
    path = settings_path or get_settings_path()
    data: Dict[str, Any] = {}
    try:
        if os.path.exists(path):
            existing = json.loads(read_text_file(path))
            if isinstance(existing, dict):
                data = existing
    except Exception:
        data = {}

    data["theme"] = normalized
    try:
        atomic_write_text(path, json.dumps(data, indent=2) + "\n")
    except Exception as exc:
        log_debug(
            "ui_settings_save_failed",
            error_type=type(exc).__name__,
            detail=short_error(str(exc)),
        )


def classify_status_tag(ok: bool, info: str) -> str:
    """Return the Treeview color tag ('ok', 'warn', or 'err') for an account status."""
    if ok:
        return "ok"
    upper = str(info or "").upper()
    if upper.startswith("NET ERR") or upper.startswith("FETCH FAIL"):
        return "warn"
    if "NET ERR" in upper or "FETCH FAIL" in upper:
        return "warn"
    return "err"


def apply_windows_titlebar_theme(root: tk.Tk, is_dark: bool) -> bool:
    """Toggle Windows DWM dark title bar (attr 20 with fallback to attr 19)."""
    if sys.platform != "win32":
        return False
    try:
        from ctypes import wintypes

        root.update_idletasks()
        user32 = ctypes.windll.user32
        dwmapi = ctypes.windll.dwmapi

        user32.GetParent.argtypes = [wintypes.HWND]
        user32.GetParent.restype = wintypes.HWND
        dwmapi.DwmSetWindowAttribute.argtypes = [
            wintypes.HWND,
            wintypes.DWORD,
            ctypes.c_void_p,
            wintypes.DWORD,
        ]
        dwmapi.DwmSetWindowAttribute.restype = ctypes.c_long

        child_hwnd = root.winfo_id()
        hwnd = user32.GetParent(child_hwnd) or child_hwnd
        if not hwnd:
            return False

        value = ctypes.c_int(1 if is_dark else 0)
        size = ctypes.sizeof(value)
        hr = dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(value), size)
        if hr != 0:
            hr = dwmapi.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(value), size)

        if hr == 0 and root.winfo_viewable():
            # Trigger non-client frame repaint on Windows 10/11 when toggled live.
            user32.SetWindowPos.argtypes = [
                wintypes.HWND,
                wintypes.HWND,
                ctypes.c_int,
                ctypes.c_int,
                ctypes.c_int,
                ctypes.c_int,
                wintypes.UINT,
            ]
            user32.SetWindowPos.restype = wintypes.BOOL
            swp_flags = 0x0001 | 0x0002 | 0x0004 | 0x0020  # NOSIZE|NOMOVE|NOZORDER|FRAMECHANGED
            user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, swp_flags)

        return hr == 0
    except Exception:
        return False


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
    """Modern flat desktop monitor using pure stdlib tkinter + ttk."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Outlook OTP & Link Monitor")
        self.root.geometry("940x590")
        self.root.minsize(760, 480)

        self.style = ttk.Style(self.root)
        self._init_clam_base()

        self.current_theme: str = load_ui_theme()
        self._border_frames: List[tk.Frame] = []
        self._divider_frames: List[tk.Frame] = []
        self._text_border_frame: Optional[tk.Frame] = None
        self._text_has_focus = False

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
        self.apply_theme(self.current_theme, persist=False)
        self._auto_load_default_file()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _init_clam_base(self) -> None:
        themes = self.style.theme_names()
        if "clam" in themes:
            self.style.theme_use("clam")
        # Use a clean borderless treearea layout; outer 1px border is drawn by our wrapper.
        self.style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])

    def _make_bordered_container(self, parent: tk.Misc) -> tk.Frame:
        border = tk.Frame(parent, bd=0, highlightthickness=0, padx=1, pady=1)
        self._border_frames.append(border)
        return border

    def _make_divider(self, parent: tk.Misc) -> tk.Frame:
        div = tk.Frame(parent, height=1, bd=0, highlightthickness=0)
        self._divider_frames.append(div)
        return div

    def _build_layout(self) -> None:
        # Top header bar
        self.header_bar = ttk.Frame(self.root, style="Header.TFrame", padding=(14, 10))
        self.header_bar.pack(side=tk.TOP, fill=tk.X)

        title_group = ttk.Frame(self.header_bar, style="Header.TFrame")
        title_group.pack(side=tk.LEFT)

        ttk.Label(
            title_group, text="Outlook OTP & Link Monitor", style="Title.TLabel"
        ).pack(side=tk.LEFT)

        self.state_badge = ttk.Label(
            title_group, text="Idle", style="BadgeIdle.TLabel"
        )
        self.state_badge.pack(side=tk.LEFT, padx=(10, 0))

        self.theme_btn = ttk.Button(
            self.header_bar,
            text="Light",
            style="Theme.TButton",
            command=self._toggle_theme,
            cursor="hand2",
        )
        self.theme_btn.pack(side=tk.RIGHT)

        self._make_divider(self.root).pack(side=tk.TOP, fill=tk.X)

        # Bottom status bar (pack before expanding paned window so it never clips)
        self.status_var = tk.StringVar(
            value="Idle — Paste accounts and click Start Monitoring"
        )
        self.status_container = ttk.Frame(self.root, style="StatusBar.TFrame")
        self.status_container.pack(side=tk.BOTTOM, fill=tk.X)
        self._make_divider(self.status_container).pack(side=tk.TOP, fill=tk.X)

        status_inner = ttk.Frame(
            self.status_container, style="StatusBar.TFrame", padding=(14, 6)
        )
        status_inner.pack(fill=tk.X)

        self.status_dot = tk.Canvas(
            status_inner, width=8, height=8, bd=0, highlightthickness=0
        )
        self._status_dot_oval = self.status_dot.create_oval(1, 1, 7, 7, outline="")
        self.status_dot.pack(side=tk.LEFT, padx=(0, 8))

        self.status_label = ttk.Label(
            status_inner,
            textvariable=self.status_var,
            style="StatusBar.TLabel",
            anchor=tk.W,
        )
        self.status_label.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Main workspace split
        body = ttk.Frame(self.root, style="App.TFrame", padding=(12, 10, 12, 10))
        body.pack(fill=tk.BOTH, expand=True)

        self.paned = ttk.PanedWindow(body, orient=tk.HORIZONTAL)
        self.paned.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(self.paned, style="App.TFrame", padding=(0, 0, 6, 0))
        right = ttk.Frame(self.paned, style="App.TFrame", padding=(6, 0, 0, 0))
        self.paned.add(left, weight=2)
        self.paned.add(right, weight=3)

        self._build_left_pane(left)
        self._build_right_pane(right)

    def _build_left_pane(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=3)
        parent.rowconfigure(1, weight=2)

        # Card 1: Accounts & Controls
        acc_border = self._make_bordered_container(parent)
        acc_border.grid(row=0, column=0, sticky="nsew", pady=(0, 10))

        acc_card = ttk.Frame(acc_border, style="Card.TFrame", padding=(12, 10))
        acc_card.pack(fill=tk.BOTH, expand=True)
        acc_card.columnconfigure(0, weight=1)
        acc_card.rowconfigure(1, weight=1)

        acc_hdr = ttk.Frame(acc_card, style="Card.TFrame")
        acc_hdr.grid(row=0, column=0, sticky="ew", pady=(0, 6))
        ttk.Label(acc_hdr, text="Accounts", style="Section.TLabel").pack(side=tk.LEFT)
        ttk.Label(acc_hdr, text="one per line", style="Muted.TLabel").pack(
            side=tk.RIGHT
        )

        self._text_border_frame = self._make_bordered_container(acc_card)
        self._text_border_frame.grid(row=1, column=0, sticky="nsew", pady=(0, 8))

        text_frame = ttk.Frame(self._text_border_frame, style="Input.TFrame")
        text_frame.pack(fill=tk.BOTH, expand=True)
        text_frame.columnconfigure(0, weight=1)
        text_frame.rowconfigure(0, weight=1)

        self.accounts_box = tk.Text(
            text_frame,
            height=8,
            width=34,
            wrap=tk.NONE,
            font=FONT_MONO,
            undo=True,
            relief=tk.FLAT,
            borderwidth=0,
            highlightthickness=0,
            padx=8,
            pady=6,
        )
        self.accounts_box.bind("<FocusIn>", self._on_accounts_focus_in)
        self.accounts_box.bind("<FocusOut>", self._on_accounts_focus_out)

        acc_vscroll = ttk.Scrollbar(
            text_frame,
            orient=tk.VERTICAL,
            style="Input.Vertical.TScrollbar",
            command=self.accounts_box.yview,
        )
        acc_hscroll = ttk.Scrollbar(
            text_frame,
            orient=tk.HORIZONTAL,
            style="Input.Horizontal.TScrollbar",
            command=self.accounts_box.xview,
        )
        self.accounts_box.configure(
            yscrollcommand=acc_vscroll.set, xscrollcommand=acc_hscroll.set
        )
        self.accounts_box.grid(row=0, column=0, sticky="nsew")
        acc_vscroll.grid(row=0, column=1, sticky="ns")
        acc_hscroll.grid(row=1, column=0, sticky="ew")

        btn_row = ttk.Frame(acc_card, style="Card.TFrame")
        btn_row.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        for col in range(3):
            btn_row.columnconfigure(col, weight=1)

        ttk.Button(
            btn_row,
            text="Load",
            style="Secondary.TButton",
            command=self._load_file_dialog,
            cursor="hand2",
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))
        ttk.Button(
            btn_row,
            text="Save",
            style="Secondary.TButton",
            command=self._save_default_file,
            cursor="hand2",
        ).grid(row=0, column=1, sticky="ew", padx=4)
        ttk.Button(
            btn_row,
            text="Clear",
            style="Secondary.TButton",
            command=self._clear_accounts,
            cursor="hand2",
        ).grid(row=0, column=2, sticky="ew", padx=(4, 0))

        toggles = ttk.Frame(acc_card, style="Card.TFrame")
        toggles.grid(row=3, column=0, sticky="ew", pady=(0, 10))
        toggles.columnconfigure(0, weight=1)
        toggles.columnconfigure(1, weight=1)

        ttk.Checkbutton(
            toggles,
            text="Auto-Copy",
            variable=self.auto_copy_var,
            style="Card.TCheckbutton",
            cursor="hand2",
        ).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=2)
        ttk.Checkbutton(
            toggles,
            text="Sound Alert",
            variable=self.sound_var,
            style="Card.TCheckbutton",
            cursor="hand2",
        ).grid(row=0, column=1, sticky="w", pady=2)
        ttk.Checkbutton(
            toggles,
            text="OTP & Links Only",
            variable=self.only_important_var,
            style="Card.TCheckbutton",
            cursor="hand2",
        ).grid(row=1, column=0, sticky="w", padx=(0, 8), pady=2)
        ttk.Checkbutton(
            toggles,
            text="Latest on Start",
            variable=self.show_initial_var,
            style="Card.TCheckbutton",
            cursor="hand2",
        ).grid(row=1, column=1, sticky="w", pady=2)

        self.start_btn = ttk.Button(
            acc_card,
            text="Start Monitoring",
            style="Primary.TButton",
            command=self._toggle_monitoring,
            cursor="hand2",
        )
        self.start_btn.grid(row=4, column=0, sticky="ew")

        # Card 2: Account Status
        st_card_border = self._make_bordered_container(parent)
        st_card_border.grid(row=1, column=0, sticky="nsew")

        st_card = ttk.Frame(st_card_border, style="Card.TFrame", padding=(12, 10))
        st_card.pack(fill=tk.BOTH, expand=True)
        st_card.columnconfigure(0, weight=1)
        st_card.rowconfigure(1, weight=1)

        ttk.Label(st_card, text="Account Status", style="Section.TLabel").grid(
            row=0, column=0, sticky="w", pady=(0, 6)
        )

        status_border = self._make_bordered_container(st_card)
        status_border.grid(row=1, column=0, sticky="nsew")

        status_frame = ttk.Frame(status_border, style="Card.TFrame")
        status_frame.pack(fill=tk.BOTH, expand=True)
        status_frame.columnconfigure(0, weight=1)
        status_frame.rowconfigure(0, weight=1)

        self.status_tree = ttk.Treeview(
            status_frame,
            columns=("account", "status"),
            show="headings",
            selectmode="browse",
            height=5,
        )
        self.status_tree.heading("account", text="Account", anchor=tk.W)
        self.status_tree.heading("status", text="Status", anchor=tk.W)
        self.status_tree.column("account", width=165, minwidth=95, stretch=True)
        self.status_tree.column("status", width=130, minwidth=90, stretch=False)

        st_vscroll = ttk.Scrollbar(
            status_frame, orient=tk.VERTICAL, command=self.status_tree.yview
        )
        self.status_tree.configure(yscrollcommand=st_vscroll.set)
        self.status_tree.grid(row=0, column=0, sticky="nsew")
        st_vscroll.grid(row=0, column=1, sticky="ns")

    def _build_right_pane(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

        feed_card_border = self._make_bordered_container(parent)
        feed_card_border.grid(row=0, column=0, sticky="nsew")

        feed_card = ttk.Frame(feed_card_border, style="Card.TFrame", padding=(12, 10))
        feed_card.pack(fill=tk.BOTH, expand=True)
        feed_card.columnconfigure(0, weight=1)
        feed_card.rowconfigure(1, weight=1)

        toolbar = ttk.Frame(feed_card, style="Card.TFrame")
        toolbar.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        toolbar.columnconfigure(0, weight=1)

        title_wrap = ttk.Frame(toolbar, style="Card.TFrame")
        title_wrap.grid(row=0, column=0, sticky="w")
        ttk.Label(title_wrap, text="Live Feed", style="Section.TLabel").pack(
            side=tk.LEFT
        )
        ttk.Label(
            title_wrap, text="double-click to copy", style="Muted.TLabel"
        ).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Button(
            toolbar,
            text="Copy",
            style="Secondary.TButton",
            command=self._copy_selected_feed,
            cursor="hand2",
        ).grid(row=0, column=1, padx=(8, 6))
        ttk.Button(
            toolbar,
            text="Clear Feed",
            style="Secondary.TButton",
            command=self._clear_feed,
            cursor="hand2",
        ).grid(row=0, column=2)

        feed_border = self._make_bordered_container(feed_card)
        feed_border.grid(row=1, column=0, sticky="nsew")

        feed_frame = ttk.Frame(feed_border, style="Card.TFrame")
        feed_frame.pack(fill=tk.BOTH, expand=True)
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

        self.feed_tree.column("time", width=72, minwidth=62, stretch=False)
        self.feed_tree.column("account", width=155, minwidth=100, stretch=False)
        self.feed_tree.column("value", width=155, minwidth=95, stretch=True)
        self.feed_tree.column("subject", width=175, minwidth=110, stretch=True)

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

    def _on_accounts_focus_in(self, _evt: tk.Event) -> None:
        self._text_has_focus = True
        if self._text_border_frame is not None:
            t = THEMES[self.current_theme]
            self._text_border_frame.configure(bg=t["accent"])

    def _on_accounts_focus_out(self, _evt: tk.Event) -> None:
        self._text_has_focus = False
        if self._text_border_frame is not None:
            t = THEMES[self.current_theme]
            self._text_border_frame.configure(bg=t["border"])

    def _toggle_theme(self) -> None:
        next_theme = "light" if self.current_theme == "dark" else "dark"
        self.apply_theme(next_theme, persist=True)

    def apply_theme(self, theme_name: str, persist: bool = True) -> None:
        """Apply 'dark' or 'light' theme live across all widgets and title bar."""
        theme = theme_name if theme_name in THEMES else DEFAULT_THEME
        self.current_theme = theme
        t = THEMES[theme]
        s = self.style

        # Root window and tk frames/dividers
        self.root.configure(bg=t["bg"])
        for frame in self._border_frames:
            frame.configure(bg=t["border"])
        if self._text_border_frame is not None and self._text_has_focus:
            self._text_border_frame.configure(bg=t["accent"])
        for div in self._divider_frames:
            div.configure(bg=t["border"])

        # Base frames
        s.configure("TFrame", background=t["bg"])
        s.configure("App.TFrame", background=t["bg"])
        s.configure("Header.TFrame", background=t["surface"])
        s.configure("Card.TFrame", background=t["surface"])
        s.configure("Input.TFrame", background=t["input_bg"])
        s.configure("StatusBar.TFrame", background=t["surface"])

        # PanedWindow & Sash
        s.configure("TPanedwindow", background=t["bg"])
        for sash_style in ("Sash", "Horizontal.Sash", "Vertical.Sash"):
            s.configure(
                sash_style,
                sashthickness=6,
                sashpad=2,
                gripcount=0,
                gripsize=0,
                background=t["bg"],
                lightcolor=t["bg"],
                darkcolor=t["bg"],
                bordercolor=t["bg"],
            )
            s.map(
                sash_style,
                background=[("active", t["border"]), ("hover", t["border"])],
                lightcolor=[("active", t["border"]), ("hover", t["border"])],
                darkcolor=[("active", t["border"]), ("hover", t["border"])],
                bordercolor=[("active", t["border"]), ("hover", t["border"])],
            )

        # Labels
        s.configure("TLabel", background=t["surface"], foreground=t["text"], font=FONT_BODY)
        s.configure(
            "Title.TLabel",
            background=t["surface"],
            foreground=t["text"],
            font=FONT_TITLE,
        )
        s.configure(
            "Section.TLabel",
            background=t["surface"],
            foreground=t["text"],
            font=FONT_SECTION,
        )
        s.configure(
            "Muted.TLabel",
            background=t["surface"],
            foreground=t["text_muted"],
            font=FONT_BODY,
        )
        s.configure(
            "StatusBar.TLabel",
            background=t["surface"],
            foreground=t["text_muted"],
            font=FONT_STATUS,
        )
        s.configure(
            "BadgeIdle.TLabel",
            background=t["surface_alt"],
            foreground=t["text_muted"],
            font=("Segoe UI", 8, "bold"),
            padding=(8, 2),
        )
        s.configure(
            "BadgeRunning.TLabel",
            background=t["surface_alt"],
            foreground=t["tag_ok"],
            font=("Segoe UI", 8, "bold"),
            padding=(8, 2),
        )

        # Primary CTA button (Start Monitoring)
        s.configure(
            "Primary.TButton",
            background=t["accent"],
            foreground=t["on_accent"],
            bordercolor=t["accent"],
            lightcolor=t["accent"],
            darkcolor=t["accent"],
            focuscolor=t["accent_hover"],
            relief="flat",
            borderwidth=1,
            padding=(14, 7),
            font=FONT_PRIMARY_BUTTON,
        )
        s.map(
            "Primary.TButton",
            background=[
                ("pressed", t["accent_pressed"]),
                ("active", t["accent_hover"]),
                ("disabled", t["surface_alt"]),
            ],
            bordercolor=[
                ("pressed", t["accent_pressed"]),
                ("active", t["accent_hover"]),
                ("disabled", t["border"]),
            ],
            lightcolor=[
                ("pressed", t["accent_pressed"]),
                ("active", t["accent_hover"]),
            ],
            darkcolor=[
                ("pressed", t["accent_pressed"]),
                ("active", t["accent_hover"]),
            ],
            foreground=[("disabled", t["text_muted"])],
        )

        # Subtle red danger button (Stop Monitoring)
        s.configure(
            "Danger.TButton",
            background=t["danger_bg"],
            foreground=t["danger_fg"],
            bordercolor=t["danger_border"],
            lightcolor=t["danger_bg"],
            darkcolor=t["danger_bg"],
            focuscolor=t["danger_hover"],
            relief="flat",
            borderwidth=1,
            padding=(14, 7),
            font=FONT_PRIMARY_BUTTON,
        )
        s.map(
            "Danger.TButton",
            background=[
                ("pressed", t["danger_pressed"]),
                ("active", t["danger_hover"]),
            ],
            bordercolor=[
                ("pressed", t["danger_border"]),
                ("active", t["danger_border"]),
            ],
            lightcolor=[
                ("pressed", t["danger_pressed"]),
                ("active", t["danger_hover"]),
            ],
            darkcolor=[
                ("pressed", t["danger_pressed"]),
                ("active", t["danger_hover"]),
            ],
            foreground=[("active", t["danger_fg"]), ("pressed", t["danger_fg"])],
        )

        # Secondary flat surface buttons (Load, Save, Clear, Copy, Clear Feed)
        s.configure(
            "Secondary.TButton",
            background=t["surface_alt"],
            foreground=t["text"],
            bordercolor=t["border"],
            lightcolor=t["surface_alt"],
            darkcolor=t["surface_alt"],
            focuscolor=t["surface_hover"],
            relief="flat",
            borderwidth=1,
            padding=(10, 5),
            font=FONT_BUTTON,
        )
        s.map(
            "Secondary.TButton",
            background=[
                ("pressed", t["surface_pressed"]),
                ("active", t["surface_hover"]),
                ("disabled", t["surface"]),
            ],
            bordercolor=[
                ("pressed", t["border_strong"]),
                ("active", t["border_strong"]),
                ("disabled", t["border"]),
            ],
            lightcolor=[
                ("pressed", t["surface_pressed"]),
                ("active", t["surface_hover"]),
            ],
            darkcolor=[
                ("pressed", t["surface_pressed"]),
                ("active", t["surface_hover"]),
            ],
            foreground=[("disabled", t["text_muted"])],
        )

        # Compact theme toggle button in header
        s.configure(
            "Theme.TButton",
            background=t["surface_alt"],
            foreground=t["text"],
            bordercolor=t["border"],
            lightcolor=t["surface_alt"],
            darkcolor=t["surface_alt"],
            focuscolor=t["surface_hover"],
            relief="flat",
            borderwidth=1,
            padding=(12, 4),
            font=FONT_SECTION,
        )
        s.map(
            "Theme.TButton",
            background=[
                ("pressed", t["surface_pressed"]),
                ("active", t["surface_hover"]),
            ],
            bordercolor=[
                ("pressed", t["border_strong"]),
                ("active", t["border_strong"]),
            ],
            lightcolor=[
                ("pressed", t["surface_pressed"]),
                ("active", t["surface_hover"]),
            ],
            darkcolor=[
                ("pressed", t["surface_pressed"]),
                ("active", t["surface_hover"]),
            ],
        )

        # Checkbuttons
        s.configure(
            "Card.TCheckbutton",
            background=t["surface"],
            foreground=t["text"],
            font=FONT_BODY,
            indicatormargin=(0, 0, 6, 0),
            indicatorcolor=t["input_bg"],
            indicatorbackground=t["input_bg"],
            indicatorforeground=t["on_accent"],
            upperbordercolor=t["border_strong"],
            lowerbordercolor=t["border_strong"],
            bordercolor=t["border_strong"],
            lightcolor=t["border_strong"],
            darkcolor=t["border_strong"],
            focuscolor=t["surface"],
            padding=(2, 3),
        )
        s.map(
            "Card.TCheckbutton",
            background=[("active", t["surface"]), ("disabled", t["surface"])],
            foreground=[("disabled", t["text_muted"]), ("active", t["text"])],
            indicatorcolor=[
                ("selected", t["accent"]),
                ("active", t["surface_hover"]),
            ],
            indicatorbackground=[
                ("selected", t["accent"]),
                ("active", t["surface_hover"]),
            ],
            indicatorforeground=[
                ("selected", t["on_accent"]),
                ("!selected", t["input_bg"]),
            ],
            upperbordercolor=[
                ("selected", t["accent"]),
                ("active", t["accent"]),
            ],
            lowerbordercolor=[
                ("selected", t["accent"]),
                ("active", t["accent"]),
            ],
            bordercolor=[
                ("selected", t["accent"]),
                ("active", t["accent"]),
            ],
        )

        # Scrollbars (card surface and text input surface variants)
        for sb_style, trough_bg in (
            ("TScrollbar", t["surface"]),
            ("Vertical.TScrollbar", t["surface"]),
            ("Horizontal.TScrollbar", t["surface"]),
            ("Input.Vertical.TScrollbar", t["input_bg"]),
            ("Input.Horizontal.TScrollbar", t["input_bg"]),
        ):
            s.configure(
                sb_style,
                background=t["scroll_thumb"],
                troughcolor=trough_bg,
                bordercolor=trough_bg,
                lightcolor=t["scroll_thumb"],
                darkcolor=t["scroll_thumb"],
                arrowcolor=t["text_muted"],
                arrowsize=12,
                gripcount=0,
                gripsize=0,
                relief="flat",
                borderwidth=0,
            )
            s.map(
                sb_style,
                background=[
                    ("pressed", t["accent"]),
                    ("active", t["scroll_thumb_hover"]),
                ],
                lightcolor=[
                    ("pressed", t["accent"]),
                    ("active", t["scroll_thumb_hover"]),
                ],
                darkcolor=[
                    ("pressed", t["accent"]),
                    ("active", t["scroll_thumb_hover"]),
                ],
                arrowcolor=[("active", t["text"]), ("pressed", t["on_accent"])],
            )

        # Treeview & Headings
        s.configure(
            "Treeview",
            background=t["surface"],
            fieldbackground=t["surface"],
            foreground=t["text"],
            bordercolor=t["surface"],
            lightcolor=t["surface"],
            darkcolor=t["surface"],
            borderwidth=0,
            relief="flat",
            rowheight=28,
            font=FONT_BODY,
        )
        s.map(
            "Treeview",
            background=[("selected", t["selection_bg"])],
            foreground=[("selected", t["selection_fg"])],
        )
        s.configure(
            "Treeview.Heading",
            background=t["header_bg"],
            foreground=t["text_muted"],
            bordercolor=t["border"],
            lightcolor=t["header_bg"],
            darkcolor=t["header_bg"],
            borderwidth=1,
            relief="flat",
            padding=(10, 6),
            font=FONT_SECTION,
        )
        s.map(
            "Treeview.Heading",
            background=[("active", t["surface_hover"])],
            foreground=[("active", t["text"])],
        )

        # Text input widget
        self.accounts_box.configure(
            bg=t["input_bg"],
            fg=t["text"],
            insertbackground=t["accent"],
            selectbackground=t["selection_bg"],
            selectforeground=t["selection_fg"],
        )

        # Treeview striping & semantic status tags
        for tree in (self.status_tree, self.feed_tree):
            tree.tag_configure("even", background=t["row_even"])
            tree.tag_configure("odd", background=t["row_odd"])

        self.status_tree.tag_configure("ok", foreground=t["tag_ok"])
        self.status_tree.tag_configure("err", foreground=t["tag_err"])
        self.status_tree.tag_configure("warn", foreground=t["tag_warn"])
        self.feed_tree.tag_configure("muted", foreground=t["text_muted"])

        # Status dot & header toggle label
        self.status_dot.configure(bg=t["surface"])
        self._update_running_visuals()
        self.theme_btn.configure(text="Light" if theme == "dark" else "Dark")

        # Native Windows DWM title bar
        apply_windows_titlebar_theme(self.root, is_dark=(theme == "dark"))

        if persist:
            save_ui_theme(theme)

    def _update_running_visuals(self) -> None:
        t = THEMES[self.current_theme]
        if self.is_running:
            self.start_btn.configure(text="Stop Monitoring", style="Danger.TButton")
            self.state_badge.configure(text="Monitoring", style="BadgeRunning.TLabel")
            self.status_dot.itemconfigure(
                self._status_dot_oval, fill=t["status_running"]
            )
        else:
            self.start_btn.configure(text="Start Monitoring", style="Primary.TButton")
            self.state_badge.configure(text="Idle", style="BadgeIdle.TLabel")
            self.status_dot.itemconfigure(self._status_dot_oval, fill=t["status_idle"])

    def _restripe_tree(self, tree: ttk.Treeview) -> None:
        for idx, iid in enumerate(tree.get_children()):
            existing = [
                tag for tag in tree.item(iid, "tags") if tag not in ("even", "odd")
            ]
            stripe = "even" if idx % 2 == 0 else "odd"
            tree.item(iid, tags=(stripe, *existing))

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
        semantic_tag = classify_status_tag(ok, status_text)
        existing = self._status_items.get(key)
        if existing and self.status_tree.exists(existing):
            stripe = next(
                (
                    tag
                    for tag in self.status_tree.item(existing, "tags")
                    if tag in ("even", "odd")
                ),
                "even",
            )
            self.status_tree.item(
                existing,
                values=(account_label, status_text),
                tags=(stripe, semantic_tag),
            )
        else:
            stripe = "even" if len(self.status_tree.get_children()) % 2 == 0 else "odd"
            iid = self.status_tree.insert(
                "",
                tk.END,
                values=(account_label, status_text),
                tags=(stripe, semantic_tag),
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

        extra_tags = () if extracted_value else ("muted",)
        iid = self.feed_tree.insert(
            "",
            0,
            values=(now_str, acc_email, display_val, subject),
            tags=("even", *extra_tags),
        )
        self._feed_values[iid] = extracted_value or subject

        children = self.feed_tree.get_children()
        if len(children) > MAX_FEED_ROWS:
            for old_iid in children[MAX_FEED_ROWS:]:
                self.feed_tree.delete(old_iid)
                self._feed_values.pop(old_iid, None)

        self._restripe_tree(self.feed_tree)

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
        self._update_running_visuals()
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
            self._update_running_visuals()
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
