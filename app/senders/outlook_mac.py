"""macOS Microsoft Outlook for Mac (Legacy Outlook) AppleScript sender."""

from __future__ import annotations

import os
import plistlib
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from app.senders.base import AccountInfo, MailMessage, MailSender, SendOutcome, SenderAvailability

OUTLOOK_APP_BUNDLE = Path("/Applications/Microsoft Outlook.app")
OUTLOOK_PREFS_PLIST = (
    Path.home()
    / "Library/Containers/com.microsoft.Outlook/Data/Library/Preferences/com.microsoft.Outlook.plist"
)

BODY_CLOSE_TAG_RE = re.compile(r"(</body>)", re.IGNORECASE)


def _is_new_outlook_mac() -> bool | None:
    """Check Outlook for Mac plist to detect New Outlook toggle without launching Outlook."""
    if not OUTLOOK_PREFS_PLIST.is_file():
        return None
    try:
        with OUTLOOK_PREFS_PLIST.open("rb") as fh:
            data = plistlib.load(fh)
        val = data.get("IsRunningNewOutlook")
        if val is None:
            return None
        return bool(val)
    except Exception:
        return None


def _run_osascript(script: str, args: list[str] | None = None, timeout: float = 20.0) -> subprocess.CompletedProcess[str]:
    cmd = ["osascript", "-"]
    if args:
        cmd.extend(args)
    return subprocess.run(
        cmd,
        input=script,
        text=True,
        capture_output=True,
        timeout=timeout,
        check=False,
    )


def _inject_signature_html(html_doc: str, sig_html: str) -> str:
    if not sig_html.strip():
        return html_doc
    sig_block = f"<br><div class=\"cm-outlook-signature\">{sig_html}</div>"
    if BODY_CLOSE_TAG_RE.search(html_doc):
        return BODY_CLOSE_TAG_RE.sub(sig_block + r"\1", html_doc, count=1)
    return html_doc + sig_block


class OutlookMacSender(MailSender):
    """Sends or drafts messages through Microsoft Outlook for Mac (Legacy Outlook) via AppleScript."""

    def __init__(self, runner: Any = None) -> None:
        self._runner = runner or _run_osascript

    def check_availability(self, allow_launch: bool = True) -> SenderAvailability:
        if sys.platform != "darwin":
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message="Outlook for Mac AppleScript sender is only available on macOS.",
            )

        if not OUTLOOK_APP_BUNDLE.exists():
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message="Microsoft Outlook is not installed.",
                detail="Install Microsoft Outlook for Mac and switch to Legacy Outlook, or use Simulation mode.",
            )

        new_outlook = _is_new_outlook_mac()
        if new_outlook is True:
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message="New Outlook for Mac is active (AppleScript disabled by Microsoft).",
                detail=(
                    "In Microsoft Outlook, click the Outlook menu → Legacy Outlook (or Help → Revert to Legacy Outlook), "
                    "or enable Simulation mode in Settings."
                ),
            )

        if not allow_launch and self._runner is _run_osascript:
            running_check = subprocess.run(
                ["pgrep", "-x", "Microsoft Outlook"],
                capture_output=True,
                check=False,
            )
            if running_check.returncode != 0:
                return SenderAvailability(
                    available=False,
                    mode="outlook_mac",
                    mode_label="Outlook for Mac (Legacy)",
                    message="Microsoft Outlook is closed.",
                    detail="Open Microsoft Outlook (Legacy) and click Refresh Outlook in Review to load accounts.",
                )

        list_script = """
        tell application "Microsoft Outlook"
            set outLines to {}
            try
                repeat with acc in (every exchange account)
                    set end of outLines to ("exchange" & tab & (name of acc as text) & tab & (email address of acc as text))
                end repeat
            end try
            try
                repeat with acc in (every imap account)
                    set end of outLines to ("imap" & tab & (name of acc as text) & tab & (email address of acc as text))
                end repeat
            end try
            try
                repeat with acc in (every pop account)
                    set end of outLines to ("pop" & tab & (name of acc as text) & tab & (email address of acc as text))
                end repeat
            end try
            set AppleScript's text item delimiters to linefeed
            return outLines as text
        end tell
        """
        try:
            proc = self._runner(list_script, [], timeout=15.0)
        except subprocess.TimeoutExpired:
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message="Microsoft Outlook did not respond within 15 seconds.",
                detail="Open Microsoft Outlook manually, make sure Legacy Outlook is active, and check macOS Automation permissions.",
            )
        except Exception as exc:
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message=f"Could not query Microsoft Outlook: {exc}",
            )

        if proc.returncode != 0:
            err = (proc.stderr or proc.stdout or "").strip()
            lowered = err.lower()
            if "-1743" in err or "not authorized" in lowered or "not permitted" in lowered:
                return SenderAvailability(
                    available=False,
                    mode="outlook_mac",
                    mode_label="Outlook for Mac (Legacy)",
                    message="macOS Automation permission denied for Microsoft Outlook.",
                    detail="Open System Settings → Privacy & Security → Automation and allow CutomMail/Python to control Microsoft Outlook.",
                )
            if "-1708" in err or "-1728" in err or "doesn't understand" in lowered:
                return SenderAvailability(
                    available=False,
                    mode="outlook_mac",
                    mode_label="Outlook for Mac (Legacy)",
                    message="Outlook does not respond to Legacy AppleScript commands.",
                    detail="Make sure Outlook is switched to Legacy Outlook (not New Outlook for Mac).",
                )
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message=f"Microsoft Outlook unavailable: {err or 'Unknown AppleScript error'}",
            )

        accounts: list[AccountInfo] = []
        for line in (proc.stdout or "").splitlines():
            parts = line.split("\t")
            if len(parts) < 3:
                continue
            kind, name, email = parts[0].strip(), parts[1].strip(), parts[2].strip()
            acc_id = email or name
            if acc_id:
                accounts.append(
                    AccountInfo(
                        id=acc_id,
                        display_name=name or email,
                        email=email,
                        kind=kind,
                    )
                )

        if not accounts:
            return SenderAvailability(
                available=False,
                mode="outlook_mac",
                mode_label="Outlook for Mac (Legacy)",
                message="No accounts configured in Legacy Outlook for Mac.",
                detail="Open Microsoft Outlook (Legacy) and add an email account before sending.",
            )

        return SenderAvailability(
            available=True,
            mode="outlook_mac",
            mode_label="Outlook for Mac (Legacy)",
            message=f"Legacy Outlook ready ({len(accounts)} account{'s' if len(accounts) != 1 else ''})",
            accounts=accounts,
        )

    def _fetch_default_signature_html(self) -> str:
        sig_script = """
        tell application "Microsoft Outlook"
            if (count of signatures) > 0 then
                return (content of signature 1) as text
            end if
            return ""
        end tell
        """
        try:
            proc = self._runner(sig_script, [], timeout=8.0)
            if proc.returncode == 0:
                return proc.stdout or ""
        except Exception:
            pass
        return ""

    def send_message(self, msg: MailMessage) -> SendOutcome:
        if sys.platform != "darwin":
            return SendOutcome(
                success=False,
                status_label="Failed",
                error="Outlook for Mac sender requires macOS.",
            )

        html_to_send = msg.html_body
        if msg.keep_signature:
            sig_html = self._fetch_default_signature_html()
            if sig_html.strip():
                html_to_send = _inject_signature_html(html_to_send, sig_html)

        tmp_dir = Path(tempfile.mkdtemp(prefix="cutommail_mac_"))
        try:
            body_file = tmp_dir / "body.html"
            body_file.write_text(html_to_send, encoding="utf-8")

            attachment_paths: list[str] = []
            for raw_path in msg.attachments:
                path = Path(raw_path).expanduser().resolve()
                if not path.is_file():
                    return SendOutcome(
                        success=False,
                        status_label="Failed",
                        error=f"Missing attachment: {path}",
                    )
                attachment_paths.append(str(path))

            # Inline images written to temp files and attached cleanly
            for img in msg.inline_images:
                img_path = tmp_dir / img.filename
                img_path.write_bytes(img.data)
                attachment_paths.append(str(img_path))

            # Args: [0]=to_email, [1]=subject, [2]=body_file, [3]=account_id, [4]=draft_flag, [5..]=attachments
            os_args = [
                msg.to_email,
                msg.subject,
                str(body_file),
                msg.account_id or "",
                "1" if msg.save_to_drafts else "0",
                *attachment_paths,
            ]

            send_script = """
            on run argv
                set toAddr to item 1 of argv
                set subjText to item 2 of argv
                set bodyPath to item 3 of argv
                set targetAccId to item 4 of argv
                set saveDraftFlag to item 5 of argv
                set attachList to {}
                if (count of argv) > 5 then
                    set attachList to items 6 thru -1 of argv
                end if

                set htmlContent to read (POSIX file bodyPath) as «class utf8»

                tell application "Microsoft Outlook"
                    set selectedAcc to missing value
                    if targetAccId is not "" then
                        try
                            repeat with acc in (every exchange account)
                                if ((email address of acc as text) is equal to targetAccId) or ((name of acc as text) is equal to targetAccId) then
                                    set selectedAcc to acc
                                    exit repeat
                                end if
                            end repeat
                        end try
                        if selectedAcc is missing value then
                            try
                                repeat with acc in (every imap account)
                                    if ((email address of acc as text) is equal to targetAccId) or ((name of acc as text) is equal to targetAccId) then
                                        set selectedAcc to acc
                                        exit repeat
                                    end if
                                end repeat
                            end try
                        end if
                        if selectedAcc is missing value then
                            try
                                repeat with acc in (every pop account)
                                    if ((email address of acc as text) is equal to targetAccId) or ((name of acc as text) is equal to targetAccId) then
                                        set selectedAcc to acc
                                        exit repeat
                                    end if
                                end repeat
                            end try
                        end if
                        if selectedAcc is missing value then
                            error ("Selected Outlook account '" & targetAccId & "' was not found.")
                        end if
                    end if

                    if selectedAcc is not missing value then
                        set newMsg to make new outgoing message with properties {subject:subjText, content:htmlContent, account:selectedAcc}
                    else
                        set newMsg to make new outgoing message with properties {subject:subjText, content:htmlContent}
                    end if

                    make new to recipient at newMsg with properties {email address:{address:toAddr}}

                    repeat with attPath in attachList
                        make new attachment at newMsg with properties {file:(POSIX file (attPath as text))}
                    end repeat

                    if saveDraftFlag is "1" then
                        save newMsg
                        return "DRAFT"
                    else
                        send newMsg
                        return "SENT"
                    end if
                end tell
            end run
            """

            proc = self._runner(send_script, os_args, timeout=30.0)
            if proc.returncode != 0:
                err = (proc.stderr or proc.stdout or "").strip()
                lowered = err.lower()
                security_blocked = "-1743" in err or "not authorized" in lowered or "not permitted" in lowered
                return SendOutcome(
                    success=False,
                    status_label="Failed",
                    security_blocked=security_blocked,
                    error=err or "Outlook AppleScript call failed.",
                )

            status_label = "Saved to Drafts" if msg.save_to_drafts else "Handed to Outlook"
            return SendOutcome(success=True, status_label=status_label)
        except subprocess.TimeoutExpired:
            return SendOutcome(
                success=False,
                status_label="Failed",
                error="Microsoft Outlook timed out while preparing or sending the message.",
            )
        except Exception as exc:
            return SendOutcome(success=False, status_label="Failed", error=str(exc))
        finally:
            for item in tmp_dir.iterdir():
                try:
                    item.unlink(missing_ok=True)
                except OSError:
                    pass
            try:
                tmp_dir.rmdir()
            except OSError:
                pass
