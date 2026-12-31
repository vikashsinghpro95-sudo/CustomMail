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


def _to_win_com_path(path: Path | str) -> str:
    """Return a normalized absolute path without Windows \\\\?\\ prefix for Outlook COM."""
    abs_path = os.path.abspath(os.path.expanduser(str(path)))
    if abs_path.startswith("\\\\?\\UNC\\"):
        return "\\\\" + abs_path[8:]
    if abs_path.startswith("\\\\?\\"):
        return abs_path[4:]
    return abs_path


def _safe_coinitialize() -> bool:
    """Initialize COM STA on the current thread; return True if CoUninitialize should pair."""
    import pythoncom
    import pywintypes

    try:
        pythoncom.CoInitialize()
        return True
    except pywintypes.com_error as exc:
        if exc.args and exc.args[0] == -2147417850:  # RPC_E_CHANGED_MODE
            return False
        raise


def _format_com_error(step: str, exc: BaseException) -> str:
    """Format COM error with exact step name and any EXCEPINFO detail."""
    args = getattr(exc, "args", ())
    base = str(exc)
    detail = ""
    if len(args) >= 3 and isinstance(args[2], (tuple, list)) and len(args[2]) >= 3:
        desc = str(args[2][2] or "").strip()
        if desc and desc not in base:
            detail = f" ({desc})"
    return f"[COM step: {step}] {base}{detail}"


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


def _get_mapi_namespace(outlook: Any) -> Any:
    """Return Outlook Session/MAPI namespace reliably."""
    session = getattr(outlook, "Session", None)
    if session is not None:
        return session
    return outlook.GetNamespace("MAPI")


def _account_matches_id(acc_obj: Any, expected_id: str, *, target_ole: Any = None) -> bool:
    """Check whether an Outlook Account COM object matches expected_id or raw pointer."""
    if acc_obj is None:
        return False
    if target_ole is not None and _ole(acc_obj) == target_ole:
        return True
    exp = expected_id.strip().lower()
    if not exp:
        return False
    wrapped = _wrap_dispatch(acc_obj)
    applied_smtp = str(getattr(wrapped, "SmtpAddress", "") or "").strip().lower()
    applied_user = str(getattr(wrapped, "UserName", "") or "").strip().lower()
    applied_name = str(getattr(wrapped, "DisplayName", "") or "").strip().lower()
    return exp in {applied_smtp, applied_user, applied_name}


def _read_accounts_from_app(outlook: Any) -> list[AccountInfo]:
    """Enumerate Session.Accounts safely via COM 1-based indexing."""
    accounts: list[AccountInfo] = []
    session = _get_mapi_namespace(outlook)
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
    raw_accounts = _get_mapi_namespace(outlook).Accounts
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
    """Apply SendUsingAccount via pywin32 _oleobj_.Invoke and verify."""
    target_ole = _ole(target_account)
    existing = getattr(mail, "SendUsingAccount", None)
    if existing is not None and _account_matches_id(existing, expected_id, target_ole=target_ole):
        return

    if dispatch_propertyputref is None:
        import pythoncom

        putref_flag = int(pythoncom.DISPATCH_PROPERTYPUTREF)
        put_flag = int(pythoncom.DISPATCH_PROPERTYPUT)
    else:
        putref_flag = int(dispatch_propertyputref)
        put_flag = 4

    ole_mail = _ole(mail)
    try:
        raw_dispid = ole_mail.GetIDsOfNames("SendUsingAccount")
        dispid = raw_dispid[0] if isinstance(raw_dispid, (tuple, list)) else int(raw_dispid)
    except Exception:
        dispid = 64209

    invoke_attempts: list[tuple[str, Callable[[], Any]]] = [
        ("Invoke(PUTREF, dispatch)", lambda: ole_mail.Invoke(dispid, 0, putref_flag, 0, target_account)),
        ("Invoke(PUTREF, raw_ole)", lambda: ole_mail.Invoke(dispid, 0, putref_flag, 0, target_ole)),
        (
            "Invoke(PUT|PUTREF, dispatch)",
            lambda: ole_mail.Invoke(dispid, 0, put_flag | putref_flag, 0, target_account),
        ),
        ("Invoke(PUT, dispatch)", lambda: ole_mail.Invoke(dispid, 0, put_flag, 0, target_account)),
    ]

    any_invoke_clean = False
    last_exc: Exception | None = None
    for label, attempt in invoke_attempts:
        try:
            attempt()
            any_invoke_clean = True
            current = getattr(mail, "SendUsingAccount", None)
            if current is not None and _account_matches_id(current, expected_id, target_ole=target_ole):
                return
        except Exception as exc:
            last_exc = exc
            logger.debug("SendUsingAccount %s raised: %s", label, exc)

    if not any_invoke_clean:
        try:
            setattr(mail, "SendUsingAccount", target_account)
            any_invoke_clean = True
        except Exception as exc:
            last_exc = exc
            logger.debug("SendUsingAccount setattr fallback raised: %s", exc)

    raw_applied = getattr(mail, "SendUsingAccount", None)
    if not any_invoke_clean and last_exc is not None:
        if account_count is not None and account_count <= 1:
            logger.warning(
                "SendUsingAccount setter failed on single-account profile (%s); continuing with Outlook default account.",
                last_exc,
            )
            return
        raise last_exc

    if raw_applied is None:
        if account_count is not None and account_count <= 1:
            logger.warning(
                "SendUsingAccount could not be verified on single-account profile (%s); continuing with Outlook default account.",
                last_exc or "returned None",
            )
            return
        raise RuntimeError("Outlook did not accept SendUsingAccount.")

    if _account_matches_id(raw_applied, expected_id, target_ole=target_ole):
        return

    applied = _wrap_dispatch(raw_applied)
    applied_smtp = str(getattr(applied, "SmtpAddress", "") or "").strip().lower()
    applied_name = str(getattr(applied, "DisplayName", "") or "").strip().lower()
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

        self._thread_local.com_initialized = _safe_coinitialize()
        self._thread_local.sent_in_worker = 0
        outlook = self._get_thread_outlook()
        try:
            # Ensure MAPI session is logged on when Outlook started headlessly without Explorer
            if int(outlook.Explorers.Count) == 0:
                _get_mapi_namespace(outlook).Logon("", "", False, False)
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
            initialized_here = _safe_coinitialize()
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
        step = "Prepare"
        try:
            step = "DispatchOutlook"
            outlook = self._get_thread_outlook()
            step = "CreateItem"
            mail = _call_with_rpc_retry(lambda: outlook.CreateItem(OL_MAIL_ITEM))

            if msg.account_id:
                step = "FindAccount"
                acc_count = int(_get_mapi_namespace(outlook).Accounts.Count)
                com_acc = _call_with_rpc_retry(lambda: _find_com_account(outlook, msg.account_id))
                if com_acc is None:
                    return SendOutcome(
                        success=False,
                        status_label="Failed",
                        error=f"Selected Outlook account '{msg.account_id}' was not found.",
                    )
                step = "SendUsingAccount"
                _set_send_using_account(mail, com_acc, msg.account_id, account_count=acc_count)

            step = "SetTo"
            mail.To = str(msg.to_email or "").strip()
            step = "SetSubject"
            mail.Subject = str(msg.subject or "")
            step = "SetBodyFormat"
            try:
                if int(getattr(mail, "BodyFormat", 0) or 0) != OL_FORMAT_HTML:
                    mail.BodyFormat = OL_FORMAT_HTML
            except Exception as fmt_exc:
                logger.debug("Outlook BodyFormat assignment skipped/warning: %s", fmt_exc)

            if msg.keep_signature:
                # Opening Inspector populates the default HTML signature when Outlook UI is available
                try:
                    step = "GetInspector"
                    inspector = _call_with_rpc_retry(lambda: mail.GetInspector)
                    existing_body = str(getattr(mail, "HTMLBody", "") or "")
                    step = "HTMLBody (with signature)"
                    mail.HTMLBody = _inject_above_signature(existing_body, msg.html_body)
                    del inspector
                except Exception as sig_exc:
                    logger.warning("Outlook GetInspector signature step failed; sending without signature: %s", sig_exc)
                    step = "HTMLBody (signature fallback)"
                    mail.HTMLBody = msg.html_body
            else:
                step = "HTMLBody"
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
                step = f"Attachments.Add({path.name})"
                mail.Attachments.Add(_to_win_com_path(path))

            # Attach inline CID images through MAPI PropertyAccessor
            if msg.inline_images:
                tmp_dir = Path(tempfile.mkdtemp(prefix="cutommail_cid_"))
                for img in msg.inline_images:
                    img_path = tmp_dir / img.filename
                    img_path.write_bytes(img.data)
                    step = f"InlineImage.Add({img.filename})"
                    att = mail.Attachments.Add(_to_win_com_path(img_path))
                    step = f"InlineImage.SetCID({img.cid})"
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
                step = "Save"
                mail.Save()
                return SendOutcome(success=True, status_label="Saved to Drafts")

            # Do NOT retry mail.Send() automatically to avoid any risk of duplicate sending
            step = "Send"
            mail.Send()
            self._thread_local.sent_in_worker = int(getattr(self._thread_local, "sent_in_worker", 0) or 0) + 1
            return SendOutcome(success=True, status_label="Handed to Outlook")

        except pywintypes.com_error as exc:
            logger.exception("Outlook Windows COM failure at step '%s' for %s", step, msg.to_email)
            hr = exc.args[0] if exc.args else None
            msg_text = _format_com_error(step, exc)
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
                        f"[COM step: {step}] Outlook blocked programmatic sending (security prompt denied or antivirus status missing). "
                        "Check Outlook's Trust Center → Programmatic Access settings and Windows antivirus status."
                    ),
                )
            return SendOutcome(success=False, status_label="Failed", error=msg_text)
        except Exception as exc:
            logger.exception("Outlook Windows unexpected failure at step '%s' for %s", step, msg.to_email)
            return SendOutcome(success=False, status_label="Failed", error=f"[COM step: {step}] {exc}")
        finally:
            if tmp_dir is not None:
                shutil.rmtree(tmp_dir, ignore_errors=True)
