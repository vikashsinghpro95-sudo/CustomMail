# CutomMail

CutomMail is a calm, minimal desktop bulk-mailing application built with Python 3.12+, `pywebview`, Jspreadsheet CE, and Quill 2. It sends an individual email per recipient through **Microsoft Outlook Classic** on Windows (via COM automation), **Microsoft Outlook for Mac (Legacy Outlook)** on macOS (via AppleScript), or **Simulation mode** (writing standards-compliant `.eml` files locally).

All JS, CSS, and UI assets are bundled locally—CutomMail makes no external CDN or network requests of its own.

---

## Features

- **Recipients grid**: 4-column Excel-like sheet (`Email`, `Subject`, `Salutation`, `Name`) supporting direct multi-cell/column paste from Excel, `.xlsx` / `.csv` import with column-mapping dialog, export, blank template generation, undo/redo, live validation, and 5,000-row responsiveness.
- **Compose**: Quill 2 rich editor (`quill.getSemanticHTML()`), greeting line (`{{Salutation}} {{Name}},`), token buttons (`{{Salutation}}`, `{{Name}}`, `{{Email}}`, `{{Subject}}`), inline CID image embedding, shared attachments with configurable size warning, and optional opt-out footer.
- **Review & Pre-flight**: Per-row HTML email preview, "Send test to myself", Outlook account picker, **Send** vs **Save to Drafts** mode, and blocking pre-flight safety checklist.
- **Send Queue & Safety**: Configurable random delays (`>= 3s`), batch pauses, rolling 24-hour daily cap across campaigns, `< 1s` Pause/Resume/Stop, SQLite per-row state tracking, crash recovery (`Unknown, check Sent Items` for in-flight rows), 5-consecutive-failure auto-stop, suppression list, duplicate `(email, subject)` warnings, and OS keep-awake while running.
- **History**: Past campaign viewer, Excel export (`.xlsx`), and one-click retry for failed rows only.
- **Themes**: Light, Dark, and System-matching themes on an 8 px grid.

---

## Setup

### Requirements

- Python **3.12+**
- **Windows 10/11**: Microsoft Edge WebView2 Runtime (pre-installed on Windows 11) and **Microsoft Outlook Classic** (desktop) with an active profile, or use Simulation mode.
- **macOS**: **Microsoft Outlook for Mac switched to Legacy Outlook** (optional; Simulation mode works out of the box without Outlook).

### Install & Run (macOS)

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
python3 main.py
```

### Install & Run (Windows PowerShell / CMD)

```bat
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

`pywin32` is gated by `; sys_platform == "win32"` in `requirements.txt`, so macOS installs and runs cleanly without `pywin32`.

---

## Testing

Run the full automated test suite (validation, HTML escaping, Quill NBSP cleanup, premailer inlining, CID extraction, delay clamping, rolling 24h daily cap, duplicate protection, crash recovery, suppression list, importer, SimulatorSender, macOS Outlook sender, and live `pywebview` UI checks):

```bash
python3 -m pytest -v
```

You can test the included [`sample_recipients.xlsx`](sample_recipients.xlsx) by importing it on the **Recipients** screen.

---

## Packaging (PyInstaller & GitHub Actions Releases)

Automated release builds for **Windows** (`CutomMail-Setup-Windows-x64.exe` installer and `CutomMail-Windows-x64.zip` portable archive) and **macOS** (`CutomMail-macOS.dmg`, `CutomMail-macOS.zip`) are configured in [`.github/workflows/release.yml`](.github/workflows/release.yml).

- On Windows, prefer **`CutomMail-Setup-Windows-x64.exe`**. If using the portable `.zip`, right-click the `.zip` → **Properties** → check **Unblock** before extracting so Windows does not mark `.NET`/`pythonnet` DLLs as blocked.

- Push a tag matching `v*` (e.g. `git tag v0.2.0 && git push origin v0.2.0`) or run the workflow manually via **Actions → Build & Release → Run workflow** to publish a new GitHub Release with both OS bundles attached.

Build locally on the target OS:

- **Windows**: run `build_win.bat` → outputs `dist\CutomMail\CutomMail.exe`
- **macOS**: run `./build_mac.sh` → outputs `dist/CutomMail.app`

---

## Data & Logs

CutomMail stores its SQLite database (`cutommail.db`), rotating logs (`logs/cutommail.log`, without email bodies), dropped attachments, and default `.eml` simulations in your per-user app data directory (`platformdirs`):

- **macOS**: `~/Library/Application Support/CutomMail`
- **Windows**: `%LOCALAPPDATA%\CutomMail`

Override the location at launch with `CUTOMMAIL_DATA_DIR=/custom/path`.

---

## Troubleshooting

- **"Only New Outlook is installed" (Windows) / "New Outlook for Mac is active" (macOS)**  
  Microsoft's New Outlook removes both Windows COM automation and macOS AppleScript automation. Switch Outlook back to **Classic / Legacy Outlook** (or turn on **Simulation mode** in **Settings** to generate `.eml` files).
- **Outlook programmatic-access security prompt or block (Windows)**  
  CutomMail stops safely without attempting to bypass Outlook security guards. Ensure Windows antivirus is active/up to date, verify **Outlook Trust Center → Programmatic Access**, and run CutomMail at the same privilege level (non-elevated) as Outlook.
- **macOS Automation permission denied (`-1743`)**  
  Go to **System Settings → Privacy & Security → Automation** and allow CutomMail (or Terminal/Python) to control **Microsoft Outlook**.
- **App closed mid-campaign**  
  Reopen CutomMail. Any row that was mid-send (`Sending`) is flagged **`Unknown, check Sent Items`** and is never re-sent automatically; remaining `Pending` rows can be resumed safely from the recovery banner.
