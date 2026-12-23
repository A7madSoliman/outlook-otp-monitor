"""Unit tests for UI theming, persistence, status tags, and live theme switching."""

from __future__ import annotations

import json
import os
import tempfile
import tkinter as tk
import unittest
from unittest.mock import patch

from src.ui import (
    DEFAULT_THEME,
    THEMES,
    OutlookMonitorApp,
    classify_status_tag,
    load_ui_theme,
    save_ui_theme,
)


class TestUiThemeHelpers(unittest.TestCase):
    def test_theme_persistence_defaults_saves_and_recovers(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            settings_path = os.path.join(tmpdir, "ui_settings.json")
            self.assertEqual(load_ui_theme(settings_path), DEFAULT_THEME)

            save_ui_theme("light", settings_path)
            self.assertEqual(load_ui_theme(settings_path), "light")
            self.assertFalse(os.path.exists(settings_path + ".tmp"))

            save_ui_theme("dark", settings_path)
            self.assertEqual(load_ui_theme(settings_path), "dark")

            # Invalid JSON falls back cleanly to default theme
            with open(settings_path, "w", encoding="utf-8") as handle:
                handle.write("{corrupted json")
            with patch("src.ui.log_debug"):
                self.assertEqual(load_ui_theme(settings_path), DEFAULT_THEME)

            # Unknown theme name falls back cleanly to default theme
            with open(settings_path, "w", encoding="utf-8") as handle:
                json.dump({"theme": "neon-purple"}, handle)
            self.assertEqual(load_ui_theme(settings_path), DEFAULT_THEME)

    def test_classify_status_tag(self):
        self.assertEqual(classify_status_tag(True, "GRAPH"), "ok")
        self.assertEqual(classify_status_tag(True, "REST"), "ok")
        self.assertEqual(classify_status_tag(True, "IMAP"), "ok")
        self.assertEqual(classify_status_tag(False, "AUTH FAIL: invalid_grant"), "err")
        self.assertEqual(classify_status_tag(False, "PARSE ERR: invalid UUID"), "err")
        self.assertEqual(classify_status_tag(False, "NET ERR: timeout"), "warn")
        self.assertEqual(classify_status_tag(False, "FETCH FAIL: HTTP 500"), "warn")


class TestUiSmoke(unittest.TestCase):
    def test_dark_and_light_live_switch_and_tree_tags(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            with patch("src.ui.get_app_dir", return_value=tmpdir):
                try:
                    root = tk.Tk()
                except tk.TclError as exc:
                    self.skipTest(f"Tk display unavailable: {exc}")
                root.withdraw()
                try:
                    app = OutlookMonitorApp(root)
                    self.assertEqual(app.style.theme_use(), "clam")
                    self.assertEqual(app.current_theme, "dark")
                    self.assertEqual(app.theme_btn.cget("text"), "Light")
                    self.assertEqual(app.start_btn.cget("text"), "Start Monitoring")
                    self.assertEqual(root.cget("bg"), THEMES["dark"]["bg"])
                    self.assertEqual(
                        app.accounts_box.cget("bg"), THEMES["dark"]["input_bg"]
                    )

                    # Populate status rows and feed rows across all tag types
                    app._upsert_account_status("ok@outlook.example", True, "GRAPH")
                    app._upsert_account_status(
                        "auth@outlook.example", False, "AUTH FAIL: bad token"
                    )
                    app._upsert_account_status(
                        "net@outlook.example", False, "NET ERR: timed out"
                    )
                    app._upsert_account_status(
                        "fetch@outlook.example", False, "FETCH FAIL: HTTP 503"
                    )
                    app._upsert_account_status(
                        "parse@outlook.example", False, "PARSE ERR: bad format"
                    )
                    app._add_feed_row(
                        "ok@outlook.example",
                        {"subject": "Login code"},
                        "482910",
                        "OTP Code",
                    )

                    status_tags = [
                        app.status_tree.item(iid, "tags")
                        for iid in app.status_tree.get_children()
                    ]
                    self.assertEqual(
                        status_tags,
                        [
                            ("even", "ok"),
                            ("odd", "err"),
                            ("even", "warn"),
                            ("odd", "warn"),
                            ("even", "err"),
                        ],
                    )

                    # Simulate live toggle while monitoring is active
                    app.is_running = True
                    app._update_running_visuals()
                    self.assertEqual(app.start_btn.cget("text"), "Stop Monitoring")
                    self.assertEqual(
                        str(app.start_btn.cget("style")), "Danger.TButton"
                    )

                    app._toggle_theme()
                    self.assertEqual(app.current_theme, "light")
                    self.assertEqual(app.theme_btn.cget("text"), "Dark")
                    self.assertEqual(root.cget("bg"), THEMES["light"]["bg"])
                    self.assertEqual(
                        app.accounts_box.cget("bg"), THEMES["light"]["input_bg"]
                    )
                    # Monitoring state preserved across theme switch
                    self.assertTrue(app.is_running)
                    self.assertEqual(app.start_btn.cget("text"), "Stop Monitoring")

                    # Persisted to ui_settings.json in app dir
                    settings_path = os.path.join(tmpdir, "ui_settings.json")
                    self.assertTrue(os.path.exists(settings_path))
                    self.assertEqual(load_ui_theme(settings_path), "light")

                    # Switch back to dark
                    app._toggle_theme()
                    self.assertEqual(app.current_theme, "dark")
                    self.assertEqual(root.cget("bg"), THEMES["dark"]["bg"])
                    self.assertEqual(load_ui_theme(settings_path), "dark")
                finally:
                    app._closing = True
                    root.destroy()


if __name__ == "__main__":
    unittest.main()
