"""Tests for queue worker, delay clamping, daily cap, pause/stop, duplicate protection, recovery, and suppression."""

from __future__ import annotations

import random
import threading
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

from app.api import BridgeAPI
from app.models import AppSettings, RecipientRow
from app.queue import CampaignWorkerManager, compute_random_delay
from app.senders.base import MailMessage, MailSender, SendOutcome, SenderAvailability
from app.storage import Storage


class FakeSender(MailSender):
    """Thread-safe fake MailSender recording sent messages and simulating failures."""

    def __init__(self, fail_emails: set[str] | None = None, security_block_on: str | None = None) -> None:
        self.fail_emails = {e.lower() for e in (fail_emails or set())}
        self.security_block_on = security_block_on.lower() if security_block_on else None
        self.sent_messages: list[MailMessage] = []
        self.init_count = 0
        self.uninit_count = 0

    def check_availability(self) -> SenderAvailability:
        return SenderAvailability(
            available=True,
            mode="fake",
            mode_label="Fake Sender",
            message="Ready",
        )

    def initialize_worker(self) -> None:
        self.init_count += 1

    def uninitialize_worker(self) -> None:
        self.uninit_count += 1

    def send_message(self, msg: MailMessage) -> SendOutcome:
        addr = msg.to_email.lower()
        if self.security_block_on and addr == self.security_block_on:
            return SendOutcome(
                success=False,
                status_label="Failed",
                security_blocked=True,
                error="Outlook security prompt denied",
            )
        if addr in self.fail_emails:
            return SendOutcome(success=False, status_label="Failed", error="Simulated failure")
        self.sent_messages.append(msg)
        return SendOutcome(success=True, status_label="Handed to Outlook")


def test_delay_calculation_never_under_3_seconds() -> None:
    rng = random.Random(42)
    for _ in range(50):
        d = compute_random_delay(1, 2, rng=rng)
        assert d >= 3.0
    for _ in range(50):
        d = compute_random_delay(10, 20, rng=rng)
        assert 10.0 <= d <= 20.0


def test_worker_writes_pre_post_state_skips_suppressed_and_stops_on_5_failures(tmp_path: Path) -> None:
    store = Storage(db_path=tmp_path / "q.db", platform_name="win32")
    store.add_suppressed(["skip@example.com"], reason="Unsubscribed")

    rows = [
        RecipientRow(0, "skip@example.com", "Subj", "Hi", "Skip"),
        RecipientRow(1, "ok1@example.com", "Subj", "Hi", "Ok1"),
        RecipientRow(2, "fail1@example.com", "Subj", "Hi", "F1"),
        RecipientRow(3, "fail2@example.com", "Subj", "Hi", "F2"),
        RecipientRow(4, "fail3@example.com", "Subj", "Hi", "F3"),
        RecipientRow(5, "fail4@example.com", "Subj", "Hi", "F4"),
        RecipientRow(6, "fail5@example.com", "Subj", "Hi", "F5"),
        RecipientRow(7, "never@example.com", "Subj", "Hi", "Never"),
    ]
    cid = store.create_campaign(
        rows=rows,
        greeting_template="{{Salutation}} {{Name}},",
        body_html="<p>Body</p>",
        attachments=[],
        append_opt_out=False,
        opt_out_text="",
        keep_signature=False,
        mode="fake",
        mode_label="Fake",
        is_simulation=False,
        save_to_drafts=False,
        account_id="",
        account_name="",
    )

    sender = FakeSender(
        fail_emails={f"fail{i}@example.com" for i in range(1, 6)}
    )
    settings = AppSettings.defaults("win32")
    settings.min_delay_seconds = 3
    settings.max_delay_seconds = 3
    settings.daily_cap = 300

    worker = CampaignWorkerManager(store, sleep_fn=lambda ev, secs: ev.is_set())
    worker.start_campaign(cid, sender, settings)
    assert worker.wait_for_finish(timeout=5.0) is True

    assert sender.init_count == 1
    assert sender.uninit_count == 1
    assert [m.to_email for m in sender.sent_messages] == ["ok1@example.com"]

    camp = store.get_campaign(cid)
    assert camp["status"] == "stopped"
    assert "5 consecutive failures" in camp["status_reason"]

    db_rows = store.get_campaign_rows(cid)
    statuses = [r["status"] for r in db_rows]
    assert statuses == ["skipped", "sent", "failed", "failed", "failed", "failed", "failed", "pending"]


def test_daily_cap_rolling_24h_across_campaigns(tmp_path: Path) -> None:
    store = Storage(db_path=tmp_path / "cap.db", platform_name="win32")
    rows1 = [RecipientRow(i, f"u{i}@example.com", "S", "Hi", f"U{i}") for i in range(3)]
    c1 = store.create_campaign(
        rows=rows1,
        greeting_template="Hi {{Name}},",
        body_html="<p>Hi</p>",
        attachments=[],
        append_opt_out=False,
        opt_out_text="",
        keep_signature=False,
        mode="fake",
        mode_label="Fake",
        is_simulation=False,
        save_to_drafts=False,
        account_id="",
        account_name="",
    )

    settings = AppSettings.defaults("win32")
    settings.daily_cap = 4

    sender = FakeSender()
    worker = CampaignWorkerManager(store, sleep_fn=lambda ev, secs: ev.is_set())
    worker.start_campaign(c1, sender, settings)
    assert worker.wait_for_finish(timeout=5.0) is True
    assert store.count_sent_last_24h() == 3

    # Second campaign should only send 1 more before hitting cap 4
    rows2 = [RecipientRow(i, f"b{i}@example.com", "S", "Hi", f"B{i}") for i in range(3)]
    c2 = store.create_campaign(
        rows=rows2,
        greeting_template="Hi {{Name}},",
        body_html="<p>Hi</p>",
        attachments=[],
        append_opt_out=False,
        opt_out_text="",
        keep_signature=False,
        mode="fake",
        mode_label="Fake",
        is_simulation=False,
        save_to_drafts=False,
        account_id="",
        account_name="",
    )
    worker.start_campaign(c2, sender, settings)
    assert worker.wait_for_finish(timeout=5.0) is True

    camp2 = store.get_campaign(c2)
    assert camp2["sent_count"] == 1
    assert camp2["pending_count"] == 2
    assert camp2["status"] == "stopped"
    assert "Daily cap reached" in camp2["status_reason"]

    # Check rolling cutoff > 24h in future clears cap
    future = datetime.now(timezone.utc) + timedelta(hours=25)
    assert store.count_sent_last_24h(reference_time=future) == 0


def test_pause_and_stop_respond_within_one_second_during_delay(tmp_path: Path) -> None:
    store = Storage(db_path=tmp_path / "pause_stop.db", platform_name="win32")
    rows = [RecipientRow(i, f"p{i}@example.com", "S", "Hi", f"P{i}") for i in range(4)]
    cid = store.create_campaign(
        rows=rows,
        greeting_template="Hi {{Name}},",
        body_html="<p>Body</p>",
        attachments=[],
        append_opt_out=False,
        opt_out_text="",
        keep_signature=False,
        mode="fake",
        mode_label="Fake",
        is_simulation=False,
        save_to_drafts=False,
        account_id="",
        account_name="",
    )

    settings = AppSettings.defaults("win32")
    settings.min_delay_seconds = 30
    settings.max_delay_seconds = 30

    sender = FakeSender()
    worker = CampaignWorkerManager(store)
    worker.start_campaign(cid, sender, settings)

    # Wait briefly for first message to send and enter 30s delay
    deadline = time.monotonic() + 3.0
    while len(sender.sent_messages) < 1 and time.monotonic() < deadline:
        time.sleep(0.05)
    assert len(sender.sent_messages) == 1

    # Pause should take effect immediately
    t_pause = time.monotonic()
    assert worker.pause() is True
    assert worker.get_status(cid)["paused"] is True
    assert (time.monotonic() - t_pause) < 0.5

    # Resume then Stop during 30s delay must stop worker in < 1 second
    assert worker.resume() is True
    t_stop = time.monotonic()
    assert worker.stop() is True
    assert worker.wait_for_finish(timeout=1.0) is True
    assert (time.monotonic() - t_stop) < 1.0
    assert len(sender.sent_messages) == 1


def test_crash_recovery_marks_sending_unknown_never_resends_and_duplicate_protection(tmp_path: Path) -> None:
    store = Storage(db_path=tmp_path / "recover.db", platform_name="win32")
    rows = [
        RecipientRow(0, "already@example.com", "Welcome", "Hi", "Already"),
        RecipientRow(1, "midcrash@example.com", "Welcome", "Hi", "Mid"),
        RecipientRow(2, "remaining@example.com", "Welcome", "Hi", "Remain"),
    ]
    cid = store.create_campaign(
        rows=rows,
        greeting_template="Hi {{Name}},",
        body_html="<p>Hello</p>",
        attachments=[],
        append_opt_out=False,
        opt_out_text="",
        keep_signature=False,
        mode="fake",
        mode_label="Fake",
        is_simulation=False,
        save_to_drafts=False,
        account_id="",
        account_name="",
    )
    db_rows = store.get_campaign_rows(cid)

    # Simulate row 0 already sent, row 1 left mid-send when app was killed
    assert store.mark_row_sending(db_rows[0]["id"]) is True
    store.mark_row_finished(db_rows[0]["id"], status="sent", status_label="Handed to Outlook")
    assert store.mark_row_sending(db_rows[1]["id"]) is True
    # Attempting to claim row 0 again must fail (duplicate protection!)
    assert store.mark_row_sending(db_rows[0]["id"]) is False

    # Check previously sent (email, subject) warning detection
    dups = store.find_previously_sent_subject_pairs(
        [RecipientRow(0, "ALREADY@example.com", "Welcome", "Hi", "A")]
    )
    assert len(dups) == 1

    # Reopen Storage + BridgeAPI -> crash recovery executes on boot
    reopened = Storage(db_path=tmp_path / "recover.db", platform_name="win32")
    recovered = reopened.recover_interrupted_campaigns()
    assert len(recovered) == 1
    assert recovered[0]["status"] == "interrupted"

    post_rows = reopened.get_campaign_rows(cid)
    assert post_rows[0]["status"] == "sent"
    assert post_rows[1]["status"] == "unknown"
    assert post_rows[1]["status_label"] == "Unknown, check Sent Items"
    assert post_rows[2]["status"] == "pending"

    # Resume campaign: ONLY row 2 ('remaining@example.com') is sent!
    sender = FakeSender()
    settings = AppSettings.defaults("win32")
    worker = CampaignWorkerManager(reopened, sleep_fn=lambda ev, secs: ev.is_set())
    worker.start_campaign(cid, sender, settings)
    assert worker.wait_for_finish(timeout=5.0) is True

    assert [m.to_email for m in sender.sent_messages] == ["remaining@example.com"]
    final_rows = reopened.get_campaign_rows(cid)
    assert [r["status"] for r in final_rows] == ["sent", "unknown", "sent"]


def test_retry_failed_rows_only_via_bridge_api(tmp_path: Path) -> None:
    store = Storage(db_path=tmp_path / "retry.db", platform_name="win32")
    rows = [
        RecipientRow(0, "sent@example.com", "S1", "Hi", "Sent"),
        RecipientRow(1, "failed@example.com", "S2", "Hi", "Failed"),
    ]
    cid = store.create_campaign(
        rows=rows,
        greeting_template="Hi {{Name}},",
        body_html="<p>Body</p>",
        attachments=[],
        append_opt_out=True,
        opt_out_text="Opt out",
        keep_signature=False,
        mode="simulator",
        mode_label="Simulation mode",
        is_simulation=True,
        save_to_drafts=False,
        account_id="",
        account_name="",
    )
    db_rows = store.get_campaign_rows(cid)
    store.mark_row_sending(db_rows[0]["id"])
    store.mark_row_finished(db_rows[0]["id"], status="sent", status_label="Handed to Outlook")
    store.mark_row_sending(db_rows[1]["id"])
    store.mark_row_finished(db_rows[1]["id"], status="failed", status_label="Failed", error_message="Boom")
    store.update_campaign_status(cid, "completed", finished=True)

    api = BridgeAPI(storage=store, log_path=tmp_path / "log.log", platform_name="win32")
    res = api.load_failed_rows_for_retry(cid)
    assert res["ok"] is True
    assert res["failed_count"] == 1
    assert res["draft"]["rows"] == [["failed@example.com", "S2", "Hi", "Failed"]]
