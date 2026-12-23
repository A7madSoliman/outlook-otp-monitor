"""Unit tests for Outlook OTP & Link Monitor core modules."""

from __future__ import annotations

import os
import tempfile
import unittest
from unittest.mock import patch

from src.extractor import extract_clean_links, extract_otp, pick_auto_copy
from src.oauth import (
    is_invalid_refresh_token_error,
    is_scope_error,
    setup_account,
)
from src.parser import (
    DEFAULT_CLIENT_ID,
    parse_account_line,
    parse_account_line_detail,
    parse_accounts_text_detailed,
)
from src.storage import (
    log_debug,
    persist_rotated_token,
    redact_secrets,
    short_error,
)

SAMPLE_UUID = "11111111-2222-3333-4444-555555555555"


def _fake_msa_token(tag: str = "DEMO") -> str:
    """Build a synthetic MSA-shaped token string for unit tests."""
    return "M." + f"R0_{tag}_" + ("X" * 32)


class FakeResponse:
    def __init__(self, status_code: int, payload: dict):
        self.status_code = status_code
        self._payload = payload

    def json(self) -> dict:
        return self._payload


class TestAccountParser(unittest.TestCase):
    def setUp(self):
        patcher = patch("src.parser.log_debug")
        self.addCleanup(patcher.stop)
        patcher.start()

    def test_strict_four_part_format(self):
        rt = _fake_msa_token("FOUR")
        line = f"user1@outlook.example:dummy_pw:{rt}:{SAMPLE_UUID}"
        acc = parse_account_line(line)
        self.assertIsNotNone(acc)
        self.assertEqual(acc["email"], "user1@outlook.example")
        self.assertEqual(acc["refresh_token"], rt)
        self.assertEqual(acc["client_id"], SAMPLE_UUID)
        self.assertNotIn("password", acc)
        self.assertNotIn("_raw_line", acc)

    def test_strict_five_part_format_prefers_msa_email(self):
        rt = _fake_msa_token("FIVE")
        line = f"alias@example.com:dummy_pw:{rt}:{SAMPLE_UUID}:primary@hotmail.example"
        acc = parse_account_line(line)
        self.assertIsNotNone(acc)
        self.assertEqual(acc["email"], "primary@hotmail.example")
        self.assertEqual(acc["client_id"], SAMPLE_UUID)

    def test_invalid_uuid_produces_clear_parse_error(self):
        rt = _fake_msa_token("BADUUID")
        line = f"user@outlook.example:dummy_pw:{rt}:not-a-valid-uuid"
        status, err = parse_account_line_detail(line, line_no=3)
        self.assertEqual(status, "error")
        self.assertEqual(err["reason"], "client_id is not a valid UUID")
        self.assertEqual(err["preview"], "user@outlook.example")
        self.assertEqual(err["line_no"], 3)

    def test_legacy_pipe_format_and_default_client_id(self):
        rt = _fake_msa_token("PIPE")
        line = f"legacy@live.example | unused_pw | {rt}"
        acc = parse_account_line(line)
        self.assertIsNotNone(acc)
        self.assertEqual(acc["email"], "legacy@live.example")
        self.assertEqual(acc["refresh_token"], rt)
        self.assertEqual(acc["client_id"], DEFAULT_CLIENT_ID)

    def test_multiline_dedup_comments_and_errors(self):
        rt1 = _fake_msa_token("ONE")
        rt2 = _fake_msa_token("TWO")
        raw = "\n".join(
            [
                "# comment line",
                "",
                f"dup@outlook.example:pw:{rt1}:{SAMPLE_UUID}",
                f"DUP@outlook.example:pw:{rt2}:{SAMPLE_UUID}",
                "broken_single_token",
                "only@outlook.example | shortpw",
            ]
        )
        accounts, errors = parse_accounts_text_detailed(raw)
        self.assertEqual(len(accounts), 1)
        self.assertEqual(accounts[0]["email"], "dup@outlook.example")
        self.assertEqual(len(errors), 2)
        self.assertEqual(errors[0]["reason"], "unrecognized account format")
        self.assertEqual(errors[1]["reason"], "no refresh token found")


class TestStorageAndRedaction(unittest.TestCase):
    def test_redact_secrets_scrubs_tokens_and_passwords(self):
        msa_tok = _fake_msa_token("SECRET")
        long_blob = "A" * 96
        fake_bearer = "FakeJwtToken_" + ("B" * 20)
        raw = (
            f"AADSTS70000: token={msa_tok} Authorization: Bearer {fake_bearer} "
            f"password=MySecretPass123 blob={long_blob}"
        )
        redacted = redact_secrets(raw)
        self.assertIn("AADSTS70000", redacted)
        self.assertNotIn(msa_tok, redacted)
        self.assertNotIn(fake_bearer, redacted)
        self.assertNotIn("MySecretPass123", redacted)
        self.assertNotIn(long_blob, redacted)
        self.assertIn("[REDACTED]", redacted)

    def test_short_error_strips_trace_ids(self):
        msg = "AADSTS70000: Provided grant is invalid. Trace ID: 12345 Correlation ID: 67890"
        self.assertEqual(short_error(msg), "AADSTS70000: Provided grant is invalid.")

    def test_atomic_token_rotation_persistence(self):
        old_rt = _fake_msa_token("OLD")
        new_rt = _fake_msa_token("NEW")
        other_rt = _fake_msa_token("OTHER")

        with tempfile.TemporaryDirectory() as tmpdir:
            acc_path = os.path.join(tmpdir, "accounts.txt")
            lines = [
                f"first@outlook.example:pw1:{old_rt}:{SAMPLE_UUID}",
                f"second@outlook.example:pw2:{other_rt}:{SAMPLE_UUID}",
            ]
            with open(acc_path, "w", encoding="utf-8") as handle:
                handle.write("\n".join(lines) + "\n")

            saved = persist_rotated_token(acc_path, lines, 1, old_rt, new_rt)
            self.assertTrue(saved)
            self.assertFalse(os.path.exists(acc_path + ".tmp"))

            with open(acc_path, "r", encoding="utf-8") as handle:
                disk_lines = handle.read().splitlines()

            self.assertEqual(
                disk_lines[0], f"first@outlook.example:pw1:{new_rt}:{SAMPLE_UUID}"
            )
            self.assertEqual(
                disk_lines[1], f"second@outlook.example:pw2:{other_rt}:{SAMPLE_UUID}"
            )

    def test_log_debug_redacts_sensitive_fields(self):
        secret_tok = _fake_msa_token("LOGTEST")
        with tempfile.TemporaryDirectory() as tmpdir:
            with patch("src.storage.get_app_dir", return_value=tmpdir):
                log_debug(
                    "unit_test_event",
                    email="user@example.com",
                    password="NeverLogThisPassword",
                    detail=f"Bearer {secret_tok}",
                )
            log_path = os.path.join(tmpdir, "debug.log")
            with open(log_path, "r", encoding="utf-8") as handle:
                content = handle.read()
            self.assertIn("unit_test_event", content)
            self.assertIn("email=user@example.com", content)
            self.assertNotIn("NeverLogThisPassword", content)
            self.assertNotIn(secret_tok, content)
            self.assertIn("password=[REDACTED]", content)


class TestOAuthFastFailAndRotation(unittest.TestCase):
    def _sample_acc(self) -> dict:
        return {
            "email": "tester@outlook.example",
            "refresh_token": _fake_msa_token("INIT"),
            "client_id": SAMPLE_UUID,
            "access_token": None,
            "scope": None,
            "tenant": "common",
            "rest_base": "https://outlook.office.com",
            "imap_host": "outlook.office365.com",
            "mode": None,
            "seen_ids": set(),
            "_line_no": 1,
        }

    def test_error_classification_invalid_token_vs_scope(self):
        dead_rt_err = (
            "AADSTS70000: The provided value for the 'refresh_token' parameter is not valid."
        )
        dead_assert_err = (
            "AADSTS70000: The provided value for the 'assertion' parameter is not valid."
        )
        scope_70000 = (
            "AADSTS70000: The request was denied because one or more scopes requested "
            "are unauthorized or expired."
        )
        scope_70011 = "AADSTS70011: The provided value for the input parameter 'scope' is not valid."

        self.assertTrue(is_invalid_refresh_token_error(dead_rt_err))
        self.assertTrue(is_invalid_refresh_token_error(dead_assert_err))
        self.assertFalse(is_scope_error(dead_rt_err))

        self.assertTrue(is_scope_error(scope_70000))
        self.assertTrue(is_scope_error(scope_70011))
        self.assertFalse(is_invalid_refresh_token_error(scope_70000))
        self.assertFalse(is_invalid_refresh_token_error(scope_70011))

    def test_fast_fail_aborts_after_3_base_requests_when_token_invalid(self):
        acc = self._sample_acc()
        calls = []

        def fake_post(url, data=None, timeout=20):
            calls.append((url, data.get("scope")))
            if "live.com" in url:
                return FakeResponse(
                    400,
                    {
                        "error": "invalid_grant",
                        "error_description": "The provided value for the input parameter 'assertion' is not valid.",
                    },
                )
            return FakeResponse(
                400,
                {
                    "error": "invalid_grant",
                    "error_description": "AADSTS70000: The provided value for the 'refresh_token' parameter is not valid.",
                },
            )

        with patch("src.oauth.requests.post", side_effect=fake_post):
            with patch("src.oauth.log_debug"):
                ok, msgs, info = setup_account(acc)

        self.assertFalse(ok)
        self.assertEqual(msgs, [])
        self.assertTrue(info.startswith("AUTH FAIL:"))
        # Must abort immediately after the 3 base endpoints (no 15 scope fallback requests).
        self.assertEqual(len(calls), 3)
        self.assertTrue(all(scope is None for _, scope in calls))

    def test_scope_error_runs_scope_fallback_and_succeeds(self):
        acc = self._sample_acc()
        rotated_rt = _fake_msa_token("ROTATED")
        calls = []
        rotated_events = []

        def fake_post(url, data=None, timeout=20):
            scope = data.get("scope")
            calls.append((url, scope))
            if scope is None:
                return FakeResponse(
                    400,
                    {
                        "error": "invalid_grant",
                        "error_description": (
                            "AADSTS70000: The request was denied because one or more scopes "
                            "requested are unauthorized or expired."
                        ),
                    },
                )
            return FakeResponse(
                200,
                {
                    "access_token": "valid_scoped_access_token",
                    "refresh_token": rotated_rt,
                    "scope": scope,
                    "expires_in": 3600,
                },
            )

        sample_msgs = [{"id": "m1", "subject": "Test", "raw_body": "Code: 482910"}]

        def on_rotate(a, old_rt, new_rt):
            rotated_events.append((a["email"], old_rt, new_rt))

        with patch("src.oauth.requests.post", side_effect=fake_post):
            with patch("src.oauth.try_mode_fetch", return_value=(sample_msgs, None)):
                with patch("src.oauth.log_debug"):
                    ok, msgs, label = setup_account(acc, on_rotate=on_rotate)

        self.assertTrue(ok)
        self.assertEqual(label, "GRAPH")
        self.assertEqual(msgs, sample_msgs)
        self.assertEqual(len(calls), 4)  # 3 base scope errors + 1 scoped graph token
        self.assertEqual(acc["refresh_token"], rotated_rt)
        self.assertEqual(len(rotated_events), 1)
        self.assertEqual(rotated_events[0][2], rotated_rt)


class TestExtractor(unittest.TestCase):
    def test_extract_numeric_and_alphanumeric_otp(self):
        self.assertEqual(
            extract_otp("Your verification code", "<p>Use code: <b>739204</b> to sign in.</p>"),
            "739204",
        )
        self.assertEqual(
            extract_otp("Steam Guard Access", "Here is your login code: K9P4X"),
            "K9P4X",
        )
        self.assertEqual(
            extract_otp("تحقق من الحساب", "رمز التحقق الخاص بك هو: 518293"),
            "518293",
        )

    def test_ignores_years_and_timestamps(self):
        body = "Sent at 14:35 on 2026. Copyright © 2026 Example Corp. Code 999999"
        self.assertIsNone(extract_otp("Monthly newsletter", body))

    def test_extract_clean_links_ranks_verification_first(self):
        html_body = """
        <img src="https://cdn.example.com/logo.png"/>
        <a href="https://example.com/privacy">Privacy</a>
        <a href="https://tracker.sendgrid.net/cl0/https%2f%2fexample.com">Track</a>
        <a href="https://app.example.com/auth/verify?token=abc123">Verify Email</a>
        """
        links = extract_clean_links(html_body)
        self.assertEqual(links[0], "https://app.example.com/auth/verify?token=abc123")
        self.assertTrue(all(".png" not in lk and "privacy" not in lk for lk in links))

    def test_pick_auto_copy_priority(self):
        links = ["https://app.example.com/confirm?token=xyz"]
        kind, val = pick_auto_copy("Your Login Code", "482910", links)
        self.assertEqual((kind, val), ("OTP Code", "482910"))

        kind2, val2 = pick_auto_copy("Confirm your registration", None, links)
        self.assertEqual((kind2, val2), ("Verification Link", links[0]))


if __name__ == "__main__":
    unittest.main()
