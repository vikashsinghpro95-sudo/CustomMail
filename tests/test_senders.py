"""Tests for SimulatorSender, OutlookMacSender, and OutlookWindowsSender guardrails & COM helpers."""

from __future__ import annotations

import email
import subprocess
import sys
from email import policy
from pathlib import Path
from types import SimpleNamespace

import pytest

from app.merge import InlineImage
from app.senders.base import MailMessage
from app.senders.outlook_mac import OutlookMacSender, _inject_signature_html
from app.senders.outlook_windows import (
    PR_ATTACH_CONTENT_ID,
    PR_ATTACH_FLAGS,
    PR_ATTACHMENT_HIDDEN,
    RPC_E_CALL_REJECTED,
    OutlookWindowsSender,
    _call_with_rpc_retry,
    _find_com_account,
    _format_com_error,
    _inject_above_signature,
    _read_accounts_from_app,
    _set_send_using_account,
    _to_win_com_path,
)
from app.senders.simulator import SimulatorSender


def test_simulator_sender_writes_valid_eml_with_cid_and_attachments(tmp_path: Path) -> None:
    attach = tmp_path / "info.txt"
    attach.write_text("attachment body", encoding="utf-8")

    sim = SimulatorSender(tmp_path / "sim_out")
    avail = sim.check_availability()
    assert avail.available is True
    assert avail.mode == "simulator"

    img = InlineImage(
        cid="img_1_abc@cutommail.local",
        filename="logo.png",
        mime_type="image/png",
        data=b"\x89PNG\r\n\x1a\n",
    )
    msg = MailMessage(
        to_email="alice@example.com",
        subject="Hello Alice",
        html_body='<html><body><p>Hi</p><img src="cid:img_1_abc@cutommail.local"></body></html>',
        plain_body="Hi",
        attachments=[str(attach)],
        inline_images=[img],
        campaign_id=12,
        row_index=0,
    )
    outcome = sim.send_message(msg)
    assert outcome.success is True
    eml_path = Path(outcome.artifact_path)
    assert eml_path.is_file()

    parsed = email.message_from_bytes(eml_path.read_bytes(), policy=policy.default)
    assert parsed["To"] == "alice@example.com"
    assert parsed["Subject"] == "Hello Alice"

    part_cids = [p.get("Content-ID") for p in parsed.walk() if p.get("Content-ID")]
    assert "<img_1_abc@cutommail.local>" in part_cids

    attachment_names = [p.get_filename() for p in parsed.walk() if p.get_content_disposition() == "attachment"]
    assert "info.txt" in attachment_names


def test_simulator_sender_failure_rate(tmp_path: Path) -> None:
    sim = SimulatorSender(tmp_path / "sim_fail", failure_rate_percent=100.0)
    outcome = sim.send_message(
        MailMessage(to_email="a@example.com", subject="Hi", html_body="<p>Hi</p>")
    )
    assert outcome.success is False
    assert outcome.status_label == "Failed"


def test_mac_outlook_sender_accounts_and_send_with_mock_runner(tmp_path: Path, monkeypatch) -> None:
    fake_bundle = tmp_path / "Microsoft Outlook.app"
    fake_bundle.mkdir()
    monkeypatch.setattr("app.senders.outlook_mac.OUTLOOK_APP_BUNDLE", fake_bundle)
    monkeypatch.setattr("app.senders.outlook_mac._is_new_outlook_mac", lambda: False)

    calls: list[tuple[str, list[str]]] = []

    def fake_runner(script: str, args: list[str] | None = None, timeout: float = 20.0):
        calls.append((script, args or []))
        if "every exchange account" in script:
            return subprocess.CompletedProcess(
                ["osascript"],
                0,
                stdout="exchange\tWork Account\tme@company.com\nimap\tPersonal\tme@personal.org\n",
                stderr="",
            )
        if "count of signatures" in script:
            return subprocess.CompletedProcess(["osascript"], 0, stdout="<p>Best, Team</p>", stderr="")
        return subprocess.CompletedProcess(["osascript"], 0, stdout="SENT\n", stderr="")

    sender = OutlookMacSender(runner=fake_runner)
    if sys.platform == "darwin":
        avail = sender.check_availability()
        assert avail.mode == "outlook_mac"
        assert avail.available is True
        assert [a.id for a in avail.accounts] == ["me@company.com", "me@personal.org"]

        outcome = sender.send_message(
            MailMessage(
                to_email="client@example.com",
                subject="Proposal",
                html_body="<html><body><p>Hello</p></body></html>",
                account_id="me@company.com",
                keep_signature=True,
                save_to_drafts=False,
            )
        )
        assert outcome.success is True
        assert outcome.status_label == "Handed to Outlook"
        assert calls[-1][1][0] == "client@example.com"
        assert calls[-1][1][1] == "Proposal"
        assert calls[-1][1][3] == "me@company.com"


def test_mac_outlook_sender_handles_tcc_denied(tmp_path: Path, monkeypatch) -> None:
    fake_bundle = tmp_path / "Microsoft Outlook.app"
    fake_bundle.mkdir()
    monkeypatch.setattr("app.senders.outlook_mac.OUTLOOK_APP_BUNDLE", fake_bundle)
    monkeypatch.setattr("app.senders.outlook_mac._is_new_outlook_mac", lambda: False)

    def denied_runner(script: str, args: list[str] | None = None, timeout: float = 20.0):
        return subprocess.CompletedProcess(
            ["osascript"],
            1,
            stdout="",
            stderr="execution error: Not authorized to send Apple events to Microsoft Outlook. (-1743)",
        )

    sender = OutlookMacSender(runner=denied_runner)
    if sys.platform == "darwin":
        avail = sender.check_availability()
        assert avail.available is False
        assert "Automation" in avail.message or "Automation" in avail.detail

        outcome = sender.send_message(
            MailMessage(to_email="a@b.com", subject="S", html_body="<p>B</p>", keep_signature=False)
        )
        assert outcome.success is False
        assert outcome.security_blocked is True


def test_windows_sender_safe_on_macos_and_signature_injection() -> None:
    win_sender = OutlookWindowsSender()
    if sys.platform != "win32":
        avail = win_sender.check_availability()
        assert avail.available is False
        assert "win32com" not in sys.modules

    sig_html = '<html><body lang="EN-US"><div class="Signature"><p>Sig</p></div></body></html>'
    merged = _inject_above_signature(sig_html, "<html><body><p>Body here</p></body></html>")
    assert merged.index("Body here") < merged.index("Signature")

    # Empty Outlook signature preserves full styled HTML body
    full_doc = "<!DOCTYPE html><html><body><p>Styled</p></body></html>"
    assert _inject_above_signature("", full_doc) == full_doc

    mac_merged = _inject_signature_html("<html><body><p>Body</p></body></html>", "<p>Sig</p>")
    assert mac_merged.index("Body") < mac_merged.index("Sig")


def test_windows_com_account_enumeration_and_send_using_account_verification() -> None:
    class FakeComAccount:
        def __init__(self, smtp: str, display: str, acc_type: int, user_name: str = "") -> None:
            self.SmtpAddress = smtp
            self.DisplayName = display
            self.AccountType = acc_type
            self.UserName = user_name
            self._oleobj_ = self

    class FakeAccountsCollection:
        def __init__(self, items: list[FakeComAccount]) -> None:
            self._items = items

        @property
        def Count(self) -> int:
            return len(self._items)

        def Item(self, idx: int) -> FakeComAccount:
            return self._items[idx - 1]

    class FakeMailOle:
        def __init__(self, mail: "FakeMailItem", accept_putref: bool = True) -> None:
            self._mail = mail
            self._accept_putref = accept_putref
            self.invoked: list[tuple[int, int, int, int, object]] = []

        def GetIDsOfNames(self, name: str) -> int:
            assert name == "SendUsingAccount"
            return 64209

        def Invoke(self, dispid: int, lcid: int, flags: int, res_wanted: int, value: object) -> None:
            self.invoked.append((dispid, lcid, flags, res_wanted, value))
            if self._accept_putref and flags == 8:  # DISPATCH_PROPERTYPUTREF == 8
                self._mail.SendUsingAccount = value

    class FakeMailItem:
        def __init__(self, accept_putref: bool = True) -> None:
            self.SendUsingAccount = None
            self._oleobj_ = FakeMailOle(self, accept_putref=accept_putref)

    acc1 = FakeComAccount("sales@company.com", "Sales Mailbox", 0)
    acc2 = FakeComAccount("alerts@company.com", "Alerts", 1)
    outlook = SimpleNamespace(Session=SimpleNamespace(Accounts=FakeAccountsCollection([acc1, acc2])))

    accounts = _read_accounts_from_app(outlook)
    assert [a.id for a in accounts] == ["sales@company.com", "alerts@company.com"]
    assert accounts[0].kind == "Exchange"
    assert accounts[1].kind == "IMAP"

    found = _find_com_account(outlook, "ALERTS@company.com")
    assert found is acc2

    mail = FakeMailItem(accept_putref=True)
    _set_send_using_account(mail, acc2, "alerts@company.com", dispatch_propertyputref=8)
    assert mail.SendUsingAccount is acc2
    assert mail._oleobj_.invoked[0][0] == 64209
    assert mail._oleobj_.invoked[0][2] == 8

    # Must raise clearly if Outlook rejects SendUsingAccount
    bad_mail = FakeMailItem(accept_putref=False)
    with pytest.raises(RuntimeError, match="did not accept SendUsingAccount"):
        _set_send_using_account(bad_mail, acc2, "alerts@company.com", dispatch_propertyputref=8)


def test_windows_rpc_busy_retry_recovers_transient_error() -> None:
    attempts = {"n": 0}

    def flaky() -> str:
        attempts["n"] += 1
        if attempts["n"] < 3:
            raise RuntimeError(RPC_E_CALL_REJECTED, "Call was rejected by callee.")
        return "ok"

    assert _call_with_rpc_retry(flaky, retries=3, backoff_seconds=0.01) == "ok"
    assert attempts["n"] == 3
    assert PR_ATTACH_CONTENT_ID.endswith("0x3712001F")
    assert PR_ATTACH_FLAGS.endswith("0x37140003")
    assert PR_ATTACHMENT_HIDDEN.endswith("0x7FFE000B")


def test_windows_send_using_account_single_profile_none_readback_and_raw_ole() -> None:
    class RawComObj:
        pass

    class FakeMailOle:
        def __init__(self, mail: "FakeMailItem") -> None:
            self._mail = mail

        def GetIDsOfNames(self, name: str) -> int:
            return 64209

        def Invoke(self, dispid: int, lcid: int, flags: int, res_wanted: int, value: object) -> None:
            # Simulate COM storing raw pointer that compares equal via _ole
            self._mail.SendUsingAccount = value

    class FakeMailItem:
        def __init__(self, return_none: bool = False) -> None:
            self._return_none = return_none
            self._raw = None

        @property
        def _oleobj_(self) -> FakeMailOle:
            return FakeMailOle(self)

        @property
        def SendUsingAccount(self):
            return None if self._return_none else self._raw

        @SendUsingAccount.setter
        def SendUsingAccount(self, v) -> None:
            self._raw = v

    raw_ptr = RawComObj()
    acc = SimpleNamespace(SmtpAddress="user@example.com", DisplayName="User", UserName="", _oleobj_=raw_ptr)

    # Single-account profile returning None on readback should not crash
    single_mail = FakeMailItem(return_none=True)
    _set_send_using_account(single_mail, acc, "user@example.com", dispatch_propertyputref=8, account_count=1)

    # Multi-account profile returning raw COM pointer matching _ole(target_account) passes cleanly
    multi_mail = FakeMailItem(return_none=False)
    _set_send_using_account(multi_mail, acc, "user@example.com", dispatch_propertyputref=8, account_count=2)


def test_windows_send_using_account_already_matching_single_fallback_and_path_helpers() -> None:
    acc = SimpleNamespace(
        SmtpAddress="user@example.com",
        DisplayName="User",
        UserName="",
        _oleobj_=object(),
    )

    # 1. If CreateItem already initialized SendUsingAccount to the target account, Invoke is skipped
    class PreselectedOle:
        def GetIDsOfNames(self, name: str) -> int:
            raise AssertionError("GetIDsOfNames should not run when already matching")

    pre_mail = SimpleNamespace(SendUsingAccount=acc, _oleobj_=PreselectedOle())
    _set_send_using_account(pre_mail, acc, "user@example.com", dispatch_propertyputref=8, account_count=2)

    # 2. If Invoke throws E_INVALIDARG (-2147024809) on a single-account profile, continue with default account
    class FailingOle:
        def GetIDsOfNames(self, name: str) -> int:
            return 64209

        def Invoke(self, *args) -> None:
            raise RuntimeError(-2147024809, "The parameter is incorrect.", None, None)

    class LockedSingleMail:
        @property
        def _oleobj_(self) -> FailingOle:
            return FailingOle()

        @property
        def SendUsingAccount(self):
            return None

        @SendUsingAccount.setter
        def SendUsingAccount(self, value) -> None:
            raise RuntimeError(-2147024809, "The parameter is incorrect.", None, None)

    _set_send_using_account(
        LockedSingleMail(), acc, "user@example.com", dispatch_propertyputref=8, account_count=1
    )

    # 3. If strict PUTREF raises E_INVALIDARG on multi-account profile but PUT (4) works, recover cleanly
    class PutOnlyOle:
        def __init__(self, mail) -> None:
            self._mail = mail
            self.flags_seen: list[int] = []

        def GetIDsOfNames(self, name: str) -> int:
            return 64209

        def Invoke(self, dispid: int, lcid: int, flags: int, res_wanted: int, value: object) -> None:
            self.flags_seen.append(flags)
            if flags == 4:
                self._mail.SendUsingAccount = value
            else:
                raise RuntimeError(-2147024809, "The parameter is incorrect.", None, None)

    class PutOnlyMail:
        def __init__(self) -> None:
            self.SendUsingAccount = None
            self._oleobj_ = PutOnlyOle(self)

    put_mail = PutOnlyMail()
    _set_send_using_account(put_mail, acc, "user@example.com", dispatch_propertyputref=8, account_count=2)
    assert put_mail.SendUsingAccount is acc
    assert 4 in put_mail._oleobj_.flags_seen

    # 4. Helper formatting and extended-path stripping
    err_msg = _format_com_error(
        "Send",
        RuntimeError(-2147024809, "The parameter is incorrect.", (0, "Microsoft Outlook", "Bad recipient"), None),
    )
    assert err_msg.startswith("[COM step: Send]")
    assert "Bad recipient" in err_msg
    assert "\\\\?\\" not in _to_win_com_path(Path("/tmp/example.pdf"))

