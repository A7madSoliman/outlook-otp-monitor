# Outlook OTP & Link Monitor

A lightweight desktop utility with a modern flat Dark/Light UI for monitoring Outlook / Hotmail / Live mailboxes locally and automatically extracting & copying incoming OTP codes and verification links.

Built with **Python standard library `tkinter` / `ttk`** (zero heavy UI frameworks) and minimal dependencies (`requests`, `certifi`).

| Dark Mode | Light Mode |
| :---: | :---: |
| ![Outlook OTP & Link Monitor — Dark Mode](docs/screenshot-dark.png) | ![Outlook OTP & Link Monitor — Light Mode](docs/screenshot-light.png) |

## Features

- **Modern Flat Native UI (Dark & Light Themes)**: Crisp, resizable `tkinter` + `ttk` interface with a live **Dark & Light theme toggle** (persisted locally in `ui_settings.json`), Windows native dark titlebar support, and zero heavy UI framework bloat.
- **Multi-Protocol Auto-Discovery**: Automatically connects via `GRAPH -> REST -> EWS -> IMAP -> POP3`.
- **Microsoft OAuth2 Token Rotation**: Automatically refreshes tokens across `consumers`, `common`, and `login.live.com` endpoints, and atomically persists rotated `refresh_token` values back to `accounts.txt`.
- **Fast-Fail Dead Token Detection**: If all 3 base endpoints explicitly reject the `refresh_token` / `assertion` itself, setup aborts immediately instead of issuing 15 redundant scope-fallback requests.
- **Smart OTP & Verification Link Extraction**: Extracts numeric/alphanumeric codes (English & Arabic prompts) and ranks verification links while filtering out tracking pixels, footers, and static assets.
- **Auto-Copy & Double-Click Copy**: Automatically copies incoming codes/links to the clipboard with optional sound alerts, plus one-click or double-click copy from the live feed.
- **Headless Self-Test CLI**: Validate account files from the terminal with `--selftest <file>`.

## Lightweight Architecture

```text
outlook-otp-monitor/
├── main.py                # Entry point (GUI launcher & --selftest CLI)
├── src/
│   ├── parser.py          # Strict 4/5-part & legacy account parser + UUID validation
│   ├── oauth.py           # OAuth2 refresh, rotation callbacks, fast-fail setup
│   ├── fetchers.py        # Mail fetchers: GRAPH -> REST -> EWS -> IMAP -> POP3
│   ├── extractor.py       # OTP code & verification link extraction/ranking
│   ├── storage.py         # Frozen-safe paths, atomic saves, redacted debug.log
│   └── ui.py              # Modern flat tkinter/ttk UI with Dark/Light themes
├── tests/
│   ├── test_core.py       # Core logic unit tests (parser, oauth, extractor, storage)
│   └── test_ui.py         # UI & theme persistence unit tests
├── accounts.example.txt   # Safe placeholder template
├── build.ps1              # Portable Windows .exe build script (PyInstaller)
├── requirements.txt       # Minimal runtime dependencies (requests, certifi)
└── requirements-dev.txt   # Development / build dependencies (pyinstaller)
```

## Supported Account Formats

Copy `accounts.example.txt` to `accounts.txt` (or paste directly into the Accounts box). Blank lines and `#` comments are ignored.

- **Strict 4-part format (recommended)**:
  ```text
  user@outlook.example:password_unused:refresh_token:client_id_uuid
  ```
- **Strict 5-part format** (with secondary/alias email):
  ```text
  user@outlook.example:password_unused:refresh_token:client_id_uuid:alias@example.com
  ```
- **Legacy delimiter formats**:
  Supports `|`, `;`, `----`, tabs, or multiple spaces as separators. If `client_id` is omitted in legacy formats, the default public client UUID is used.

> Note: Passwords in pasted lines are ignored for OAuth2 authentication and are never stored in memory or written to logs.

## Running from Source

Requires Python 3.10+.

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
python main.py
```

Run the unit test suite:

```powershell
python -m unittest discover -s tests -v
```

## Building the Portable `.exe`

```powershell
pip install -r requirements-dev.txt
.\build.ps1
```

Or specify an explicit Python interpreter:

```powershell
.\build.ps1 -PythonExe "C:\Path\To\python.exe"
```

The portable executable is generated at `dist\OutlookMonitor.exe`.

## Headless Self-Test (`--selftest`)

Validate an accounts file without launching the GUI:

```powershell
# From source
python main.py --selftest path\to\accounts.txt

# Or with the built portable executable
.\dist\OutlookMonitor.exe --selftest path\to\accounts.txt
```

Results are printed to stdout (when attached) and saved to `selftest_result.txt` in the application directory. Exit codes:
- `0` — All accounts parsed and connected successfully.
- `1` — One or more accounts failed parsing or authentication.
- `2` — Could not read the specified accounts file.

## Privacy & Security

- **100% Local Execution**: No telemetry, no analytics, and no third-party relay servers.
- **Official Microsoft Endpoints Only**: Network traffic goes strictly to Microsoft OAuth2 and mail hosts (`login.microsoftonline.com`, `login.live.com`, `graph.microsoft.com`, `outlook.office.com`, `outlook.office365.com`, `outlook.live.com`).
- **Redacted Rotating Logs**: Diagnostic events are written to `debug.log` (capped at 1 MiB with `.1` rotation) with refresh tokens, bearer tokens, passwords, and long token blobs automatically scrubbed to `[REDACTED]`.
- **Atomic Token Persistence**: Rotated refresh tokens are written via temporary sibling files and `os.replace` to avoid corrupting `accounts.txt`.

## Troubleshooting

| Status / Error | Likely Cause | Recommended Fix |
|---|---|---|
| `AUTH FAIL: AADSTS70000` (`refresh_token` / `assertion` is not valid) | The refresh token is expired, revoked, malformed, or already invalidated on Microsoft's side. Fast-fail aborts after the 3 base endpoints. | Generate a fresh OAuth2 refresh token for the account and update `accounts.txt`. |
| `AUTH FAIL: AADSTS70000` (`one or more scopes requested are unauthorized or expired`) or `AADSTS70011` | The refresh token itself may be valid, but the requested mail scope (`Mail.Read`, `IMAP`, etc.) is not consented for that `client_id`. | Re-authorize the token with `offline_access` plus `https://graph.microsoft.com/Mail.Read` (or `IMAP.AccessAsUser.All`), and ensure the matching `client_id` UUID is used. |
| `AUTH FAIL: AADSTS70008` / `AADSTS700082` / `AADSTS50173` | Refresh token expired due to inactivity or account password/security change. | Re-authenticate the account to obtain a new refresh token. |
| `PARSE ERR: client_id is not a valid UUID` | The 4th colon-separated field is malformed. | Verify the line uses `email:password:refresh_token:xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx`. |
| `NET ERR` | DNS failure, proxy/firewall block, TLS error, or timeout. | Check internet connectivity, proxy settings, and firewall rules for Microsoft domains. |
| `FETCH FAIL` | Token succeeded, but all 5 mail protocols (`GRAPH`, `REST`, `EWS`, `IMAP`, `POP3`) rejected mail access. | Check `debug.log` for per-protocol HTTP/IMAP error codes and verify mailbox permissions. |

## License

Released under the [MIT License](LICENSE).
