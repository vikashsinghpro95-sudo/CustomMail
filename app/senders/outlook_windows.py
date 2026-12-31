"""Windows Outlook Classic COM automation sender.

win32com / pythoncom are imported ONLY inside methods in this module so the
application starts and tests cleanly on macOS without pywin32 installed.
"""

from __future__ import annotations

import logging
import os
import re
import shutil
import sys
import tempfile
import threading
import time
from pathlib import Path
from typing import Any, Callable, TypeVar

from app.senders.base import AccountInfo, MailMessage, MailSender, SendOutcome, SenderAvailability

logger = logging.getLogger("cutommail.outlook_windows")

PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
PR_ATTACH_FLAGS = "http://schemas.microsoft.com/mapi/proptag/0x37140003"
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"

OL_MAIL_ITEM = 0
OL_FORMAT_HTML = 2

RPC_E_CALL_REJECTED = -2147418111
RPC_E_SERVERCALL_RETRYLATER = -2147417846
TRANSIENT_COM_HRESULTS = {RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER}

ACCOUNT_TYPE_LABELS = {
    0: "Exchange",
    1: "IMAP",
    2: "POP3",
    3: "HTTP",
    4: "EAS",
    5: "Other",
}

BODY_OPEN_TAG_RE = re.compile(r"(<body\b[^>]*>)", re.IGNORECASE)
BODY_INNER_RE = re.compile(r"<body\b[^>]*>(.*)</body>", re.IGNORECASE | re.DOTALL)

T = TypeVar("T")


def _extract_inner_body(html_doc: str) -> str:
    match = BODY_INNER_RE.search(html_doc or "")
    return match.group(1).strip() if match else (html_doc or "")


def _inject_above_signature(existing_html: str, full_rendered_html: str) -> str:
    """Insert rendered message body directly inside <body> above Outlook's signature."""
    if not existing_html or not existing_html.strip():
        return full_rendered_html
    inner_body_html = _extract_inner_body(full_rendered_html)
    match = BODY_OPEN_TAG_RE.search(existing_html)
    if match:
        insert_pos = match.end()
        return (
            existing_html[:insert_pos]
            + f'<div class="cm-body">{inner_body_html}</div><br>'
            + existing_html[insert_pos:]
        )
    return f"<div>{inner_body_html}</div><br>{existing_html}"


def _ole(obj: Any) -> Any:
    """Return underlying PyIDispatch (_oleobj_) if wrapped by pywin32."""
    return getattr(obj, "_oleobj_", obj)


def _wrap_dispatch(obj: Any) -> Any:
    """Wrap raw PyIDispatch COM pointers in dynamic.CDispatch when needed."""
    if obj is None:
        return None
    if hasattr(obj, "SmtpAddress") or hasattr(obj, "DisplayName") or hasattr(obj, "UserName"):
        return obj
    if sys.platform == "win32":
        try:
            import win32com.client.dynamic

            return win32com.client.dynamic.Dispatch(obj)
        except Exception:
            return obj
    return obj


def _call_with_rpc_retry(
    fn: Callable[[], T],
    *,
    retries: int = 3,
    backoff_seconds: float = 0.4,
) -> T:
    """Retry transient Outlook COM busy responses (RPC_E_CALL_REJECTED / RETRYLATER)."""
    last_exc: Exception | None = None
    for attempt in range(retries + 1):
        try:
            return fn()
        except Exception as exc:
            args = getattr(exc, "args", ())
            hr = args[0] if args else None
            if hr in TRANSIENT_COM_HRESULTS and attempt < retries:
                last_exc = exc
                time.sleep(backoff_seconds * (attempt + 1))
                continue
            raise
    assert last_exc is not None
    raise last_exc


def _detect_outlook_installation_win32() -> dict[str, Any]:
    """Inspect Windows registry/paths to distinguish Classic vs New Outlook and profiles."""
    import winreg

    has_classic = False
    has_new_outlook = False
    use_new_outlook_flag = False
    has_profile = False

    # Check Classic OUTLOOK.EXE App Path
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        for subkey in (
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
            r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
        ):
            try:
                with winreg.OpenKey(root, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    if val and Path(val).exists():
                        has_classic = True
            except OSError:
                continue

    # Check Outlook.Application COM registration
    if not has_classic:
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Outlook.Application\CLSID"):
                has_classic = True
        except OSError:
            pass

    # Check New Outlook (olk.exe / Store package / UseNewOutlook flag)
    local_app = os.environ.get("LOCALAPPDATA", "")
    if local_app:
        olk_candidates = list(Path(local_app).glob("Microsoft/WindowsApps/olk.exe"))
        store_pkgs = list(Path(local_app).glob("Packages/Microsoft.OutlookForWindows_*"))
        if olk_candidates or store_pkgs:
            has_new_outlook = True

    try:
        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Office\16.0\Outlook\Preferences",
        ) as key:
            use_new, _ = winreg.QueryValueEx(key, "UseNewOutlook")
            if int(use_new) == 1:
                has_new_outlook = True
                use_new_outlook_flag = True
    except OSError:
        pass

    # Check MAPI profiles for Outlook 2016/365 (16.0) and 2013 (15.0)
    for ver in ("16.0", "15.0"):
        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                rf"Software\Microsoft\Office\{ver}\Outlook\Profiles",
            ) as key:
                subkey_count, _, _ = winreg.QueryInfoKey(key)
                if subkey_count > 0:
                    has_profile = True
                    break
        except OSError:
            continue

    return {
        "has_classic": has_classic,
        "has_new_outlook": has_new_outlook,
        "use_new_outlook_flag": use_new_outlook_flag,
        "has_profile": has_profile,
    }


def _dispatch_outlook() -> Any:
    """Create Outlook.Application using late-bound dynamic dispatch (PyInstaller-safe)."""
    import win32com.client.dynamic

    return win32com.client.dynamic.Dispatch("Outlook.Application")


def _read_accounts_from_app(outlook: Any) -> list[AccountInfo]:
    """Enumerate Session.Accounts safely via COM 1-based indexing."""
    accounts: list[AccountInfo] = []
    session = outlook.Session
    raw_accounts = session.Accounts
    count = int(raw_accounts.Count)
    for idx in range(1, count + 1):
        acc = _wrap_dispatch(raw_accounts.Item(idx))
        smtp = str(getattr(acc, "SmtpAddress", "") or "").strip()
        user_name = str(getattr(acc, "UserName", "") or "").strip()
        display = str(getattr(acc, "DisplayName", "") or smtp or user_name or f"Account {idx}").strip()
        email_addr = smtp or (user_name if "@" in user_name else "")
        acc_id = email_addr or display
        raw_type = getattr(acc, "AccountType", None)
        kind = ACCOUNT_TYPE_LABELS.get(raw_type, str(raw_type or "")) if raw_type is not None else ""
        accounts.append(
            AccountInfo(
                id=acc_id,
                display_name=display,
                email=email_addr,
                kind=kind,
            )
        )
    return accounts


def _find_com_account(outlook: Any, account_id: str) -> Any | None:
    if not account_id:
        return None
    target = account_id.strip().lower()
    raw_accounts = outlook.Session.Accounts
    for idx in range(1, int(raw_accounts.Count) + 1):
        acc = _wrap_dispatch(raw_accounts.Item(idx))
        smtp = str(getattr(acc, "SmtpAddress", "") or "").strip().lower()
        user_name = str(getattr(acc, "UserName", "") or "").strip().lower()
        display = str(getattr(acc, "DisplayName", "") or "").strip().lower()
        if target in {smtp, user_name, display}:
            return acc
    return None


def _set_send_using_account(
    mail: Any,
    target_account: Any,
    expected_id: str,
    *,
    dispatch_propertyputref: int | None = None,
    account_count: int | None = None,
) -> None:
    """Apply SendUsingAccount via pywin32 _oleobj_.Invoke DISPATCH_PROPERTYPUTREF and verify."""
    if dispatch_propertyputref is None:
        import pythoncom

        dispatch_propertyputref = pythoncom.DISPATCH_PROPERTYPUTREF

    ole_mail = _ole(mail)
    try:
        raw_dispid = ole_mail.GetIDsOfNames("SendUsingAccount")
        dispid = raw_dispid[0] if isinstance(raw_dispid, (tuple, list)) else int(raw_dispid)
    except Exception:
        dispid = 64209

    try:
        ole_mail.Invoke(
            dispid,
            0,
            dispatch_propertyputref,
            0,
            _ole(target_account),
        )
    except Exception:
        # Fallback to direct property assignment if Invoke rejects _oleobj_
        setattr(mail, "SendUsingAccount", target_account)

    raw_applied = getattr(mail, "SendUsingAccount", None)
    if raw_applied is None:
        if account_count is not None and account_count <= 1:
            logger.debug("SendUsingAccount read back None on single-account profile; continuing with default account")
            return
        raise RuntimeError("Outlook did not accept SendUsingAccount.")

    applied = _wrap_dispatch(raw_applied)
    if _ole(applied) == _ole(target_account):
        return

    applied_smtp = str(getattr(applied, "SmtpAddress", "") or "").strip().lower()
    applied_user = str(getattr(applied, "UserName", "") or "").strip().lower()
    applied_name = str(getattr(applied, "DisplayName", "") or "").strip().lower()
    exp = expected_id.strip().lower()
    if exp not in {applied_smtp, applied_user, applied_name}:
        raise RuntimeError(
            f"SendUsingAccount verification failed: expected '{expected_id}', got '{applied_smtp or applied_name or repr(applied)}'."
        )


class OutlookWindowsSender(MailSender):
    """Sends or drafts messages through Microsoft Outlook Classic COM on Windows."""

    def __init__(self) -> None:
        self._thread_local = threading.local()

    def _get_thread_outlook(self) -> Any:
        outlook = getattr(self._thread_local, "outlook", None)
        if outlook is None:
            outlook = _call_with_rpc_retry(_dispatch_outlook)
            self._thread_local.outlook = outlook
        return outlook

    def initialize_worker(self) -> None:
        if sys.platform != "win32":
            return
        import pythoncom

        pythoncom.CoInitialize()
        self._thread_local.com_initialized = True
        self._thread_local.sent_in_worker = 0
        outlook = self._get_thread_outlook()
        try:
            # Ensure MAPI session is logged on when Outlook started headlessly without Explorer
            if int(outlook.Explorers.Count) == 0:
                outlook.Session.Logon("", "", False, False)
        except Exception as exc:
            logger.debug("Outlook Session.Logon skipped/warning: %s", exc)

    def uninitialize_worker(self) -> None:
        if sys.platform != "win32":
            return
        outlook = getattr(self._thread_local, "outlook", None)
        sent_count = int(getattr(self._thread_local, "sent_in_worker", 0) or 0)
        if outlook is not None and sent_count > 0:
            try:
                # If Outlook has no visible window open, nudge Outbox sync cleanly
                if int(outlook.Explorers.Count) == 0:
                    outlook.Session.SendAndReceive(False)
            except Exception as exc:
                logger.debug("SendAndReceive warning on worker exit: %s", exc)

        self._thread_local.outlook = None
        self._thread_local.sent_in_worker = 0
        if getattr(self._thread_local, "com_initialized", False):
            import pythoncom

            pythoncom.CoUninitialize()
            self._thread_local.com_initialized = False

    def check_availability(self) -> SenderAvailability:
        if sys.platform != "win32":
            return SenderAvailability(
                available=False,
                mode="outlook_windows",
                mode_label="Outlook Classic",
                message="Outlook Classic COM automation is only available on Windows.",
            )

        try:
            import pythoncom
            import win32com.client.dynamic  # noqa: F401
        except ImportError:
            return SenderAvailability(
                available=False,
                mode="outlook_windows",
                mode_label="Outlook Classic",
                message="pywin32 is not installed.",
                detail="Run 'pip install pywin32' in the Windows Python environment.",
            )

        install_info = _detect_outlook_installation_win32()
        if not install_info["has_classic"]:
            if install_info["has_new_outlook"]:
                return SenderAvailability(
                    available=False,
                    mode="outlook_windows",
                    mode_label="Outlook Classic",
                    message="Only New Outlook is installed.",
                    detail=(
                        "New Outlook for Windows does not support COM automation. "
                        "Install or switch back to Microsoft Outlook Classic (desktop), "
                        "or enable Simulation mode in Settings."
                    ),
                )
            return SenderAvailability(
                available=False,
                mode="outlook_windows",
                mode_label="Outlook Classic",
                message="Microsoft Outlook Classic is not installed.",
                detail="Install Microsoft Outlook Classic and configure an email profile, or use Simulation mode.",
            )

        if install_info["use_new_outlook_flag"]:
            return SenderAvailability(
                available=False,
                mode="outlook_windows",
                mode_label="Outlook Classic",
                message="Outlook is currently switched to New Outlook.",
                detail=(
                    "Turn OFF the 'New Outlook' toggle in Outlook's title bar to switch back to Outlook Classic, "
                    "or enable Simulation mode in Settings."
                ),
            )

        initialized_here = False
        try:
            pythoncom.CoInitialize()
            initialized_here = True
            outlook = _call_with_rpc_retry(_dispatch_outlook)
            accounts = _call_with_rpc_retry(lambda: _read_accounts_from_app(outlook))
        except Exception as exc:
            msg = str(exc)
            detail = (
                "Ensure Microsoft Outlook Classic can open normally and no Windows UAC/administrator "
                "privilege mismatch exists between CutomMail and Outlook."
            )
            if not install_info["has_profile"]:
                detail = (
                    "No Outlook mail profile was detected in the registry. Open Outlook Classic once to finish profile setup. "
                    + detail
                )
            return SenderAvailability(
                available=False,
                mode="outlook_windows",
                mode_label="Outlook Classic",
                message=f"Outlook COM unavailable: {msg}",
                detail=detail,
            )
        finally:
            if initialized_here:
                pythoncom.CoUninitialize()

        if not accounts:
            return SenderAvailability(
                available=False,
                mode="outlook_windows",
                mode_label="Outlook Classic",
                message="No Outlook email profile or account found.",
                detail="Open Outlook Classic and add at least one email account before sending.",
            )

        return SenderAvailability(
            available=True,
            mode="outlook_windows",
            mode_label="Outlook Classic",
            message=f"Outlook Classic ready ({len(accounts)} account{'s' if len(accounts) != 1 else ''})",
            accounts=accounts,
        )

    def send_message(self, msg: MailMessage) -> SendOutcome:
        if sys.platform != "win32":
            return SendOutcome(
                success=False,
                status_label="Failed",
                error="Outlook Classic COM sender requires Windows.",
            )

        import pywintypes

        tmp_dir: Path | None = None
        try:
            outlook = self._get_thread_outlook()
            mail = _call_with_rpc_retry(lambda: outlook.CreateItem(OL_MAIL_ITEM))
            mail.To = msg.to_email
            mail.Subject = msg.subject
            mail.BodyFormat = OL_FORMAT_HTML

            if msg.account_id:
                acc_count = int(outlook.Session.Accounts.Count)
                com_acc = _call_with_rpc_retry(lambda: _find_com_account(outlook, msg.account_id))
                if com_acc is None:
                    return SendOutcome(
                        success=False,
                        status_label="Failed",
                        error=f"Selected Outlook account '{msg.account_id}' was not found.",
                    )
                _set_send_using_account(mail, com_acc, msg.account_id, account_count=acc_count)

            if msg.keep_signature:
                # Opening Inspector populates the default HTML signature when Outlook UI is available
                try:
                    inspector = _call_with_rpc_retry(lambda: mail.GetInspector)
                    existing_body = str(getattr(mail, "HTMLBody", "") or "")
                    mail.HTMLBody = _inject_above_signature(existing_body, msg.html_body)
                    del inspector
                except Exception as sig_exc:
                    logger.warning("Outlook GetInspector signature step failed; sending without signature: %s", sig_exc)
                    mail.HTMLBody = msg.html_body
            else:
                mail.HTMLBody = msg.html_body

            # Attach files by absolute path
            for raw_path in msg.attachments:
                path = Path(raw_path).expanduser().resolve()
                if not path.is_file():
                    return SendOutcome(
                        success=False,
                        status_label="Failed",
                        error=f"Missing attachment: {path}",
                    )
                mail.Attachments.Add(str(path))

            # Attach inline CID images through MAPI PropertyAccessor
            if msg.inline_images:
                tmp_dir = Path(tempfile.mkdtemp(prefix="cutommail_cid_"))
                for img in msg.inline_images:
                    img_path = tmp_dir / img.filename
                    img_path.write_bytes(img.data)
                    att = mail.Attachments.Add(str(img_path))
                    att.PropertyAccessor.SetProperty(PR_ATTACH_CONTENT_ID, img.cid)
                    try:
                        att.PropertyAccessor.SetProperty(PR_ATTACH_FLAGS, 4)  # attRenderedInBody
                    except Exception:
                        pass
                    try:
                        att.PropertyAccessor.SetProperty(PR_ATTACHMENT_HIDDEN, True)
                    except Exception:
                        pass

            if msg.save_to_drafts:
                mail.Save()
                return SendOutcome(success=True, status_label="Saved to Drafts")

            # Do NOT retry mail.Send() automatically to avoid any risk of duplicate sending
            mail.Send()
            self._thread_local.sent_in_worker = int(getattr(self._thread_local, "sent_in_worker", 0) or 0) + 1
            return SendOutcome(success=True, status_label="Handed to Outlook")

        except pywintypes.com_error as exc:
            hr = exc.args[0] if exc.args else None
            msg_text = str(exc)
            lowered = msg_text.lower()
            is_security_block = (
                hr in (-2147467260, -2147024891, 287)  # E_ABORT, E_ACCESSDENIED, Outlook guard
                or "program is trying to send" in lowered
                or "object model" in lowered
                or "security" in lowered
                or "denied" in lowered
                or "aborted" in lowered
            )
            if is_security_block:
                return SendOutcome(
                    success=False,
                    status_label="Failed",
                    security_blocked=True,
                    error=(
                        "Outlook blocked programmatic sending (security prompt denied or antivirus status missing). "
                        "Check Outlook's Trust Center → Programmatic Access settings and Windows antivirus status."
                    ),
                )
            return SendOutcome(success=False, status_label="Failed", error=msg_text)
        except Exception as exc:
            return SendOutcome(success=False, status_label="Failed", error=str(exc))
        finally:
            if tmp_dir is not None:
                shutil.rmtree(tmp_dir, ignore_errors=True)
