"""Background campaign send worker with interruptible delays, caps, and sleep prevention."""

from __future__ import annotations

import logging
import os
import random
import subprocess
import sys
import threading
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Callable

from app.merge import render_email_for_recipient
from app.models import AppSettings, RecipientRow
from app.senders.base import MailMessage, MailSender
from app.storage import Storage

logger = logging.getLogger("cutommail.queue")

MAX_CONSECUTIVE_FAILURES = 5


def compute_random_delay(
    min_delay_seconds: int,
    max_delay_seconds: int,
    rng: random.Random | None = None,
) -> float:
    """Compute a random delay clamped strictly to >= 3.0 seconds."""
    low = max(3.0, float(min_delay_seconds))
    high = max(low, float(max_delay_seconds))
    generator = rng or random.Random()
    return generator.uniform(low, high)


class ExecutionKeepAwake:
    """Prevent OS sleep while a campaign runs and release cleanly afterwards."""

    def __init__(self) -> None:
        self._mac_proc: subprocess.Popen[bytes] | None = None
        self._win_active = False

    def __enter__(self) -> ExecutionKeepAwake:
        if sys.platform == "win32":
            try:
                import ctypes

                ES_CONTINUOUS = 0x80000000
                ES_SYSTEM_REQUIRED = 0x00000001
                ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED)
                self._win_active = True
            except Exception as exc:
                logger.warning("Could not acquire Windows keep-awake state: %s", exc)
        elif sys.platform == "darwin":
            try:
                self._mac_proc = subprocess.Popen(
                    ["caffeinate", "-i", "-w", str(os.getpid())],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
            except Exception as exc:
                logger.warning("Could not start caffeinate keep-awake: %s", exc)
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        if sys.platform == "win32" and self._win_active:
            try:
                import ctypes

                ES_CONTINUOUS = 0x80000000
                ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS)
            except Exception:
                pass
            self._win_active = False
        if self._mac_proc is not None:
            try:
                self._mac_proc.terminate()
                self._mac_proc.wait(timeout=2.0)
            except Exception:
                try:
                    self._mac_proc.kill()
                except Exception:
                    pass
            self._mac_proc = None


class CampaignWorkerManager:
    """Coordinates a single active background sending thread with sub-second Pause/Resume/Stop."""

    def __init__(
        self,
        storage: Storage,
        *,
        rng: random.Random | None = None,
        clock: Callable[[], float] | None = None,
        sleep_fn: Callable[[threading.Event, float], bool] | None = None,
    ) -> None:
        self._storage = storage
        self._rng = rng or random.Random()
        self._clock = clock or time.monotonic
        self._sleep_fn = sleep_fn

        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._stop_event = threading.Event()
        self._wake_event = threading.Event()

        self._active_campaign_id: int | None = None
        self._state: str = "idle"  # idle | running | paused | stopping | completed | stopped
        self._paused: bool = False
        self._pause_reason: str = ""
        self._wait_kind: str = ""  # "" | "delay" | "batch_pause"
        self._countdown_seconds: float = 0.0
        self._estimated_finish_iso: str = ""
        self._current_email: str = ""
        self._consecutive_failures: int = 0
        self._last_error: str = ""
        self._stop_reason: str = ""
        self._daily_cap_count_counts_sim: bool = False

    def is_running(self) -> bool:
        with self._lock:
            return self._thread is not None and self._thread.is_alive()

    def start_campaign(
        self,
        campaign_id: int,
        sender: MailSender,
        settings: AppSettings,
        *,
        count_sim_in_daily_cap: bool = False,
    ) -> None:
        """Start processing pending rows of campaign_id in a background thread."""
        with self._lock:
            if self._thread is not None and self._thread.is_alive():
                raise RuntimeError("A campaign is already running.")
            self._stop_event.clear()
            self._wake_event.clear()
            self._active_campaign_id = campaign_id
            self._state = "running"
            self._paused = False
            self._pause_reason = ""
            self._wait_kind = ""
            self._countdown_seconds = 0.0
            self._estimated_finish_iso = ""
            self._current_email = ""
            self._consecutive_failures = 0
            self._last_error = ""
            self._stop_reason = ""
            self._daily_cap_count_counts_sim = count_sim_in_daily_cap

            self._storage.update_campaign_status(campaign_id, "running", reason="")
            self._thread = threading.Thread(
                target=self._run_worker,
                args=(campaign_id, sender, settings),
                name=f"CutomMailWorker-{campaign_id}",
                daemon=True,
            )
            self._thread.start()

    def pause(self) -> bool:
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                return False
            if self._paused:
                return True
            self._paused = True
            self._state = "paused"
            if self._active_campaign_id is not None:
                self._storage.update_campaign_status(self._active_campaign_id, "paused", reason="Paused by user")
            self._wake_event.set()
            return True

    def resume(self) -> bool:
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                return False
            if not self._paused:
                return True
            self._paused = False
            self._state = "running"
            if self._active_campaign_id is not None:
                self._storage.update_campaign_status(self._active_campaign_id, "running", reason="")
            self._wake_event.set()
            return True

    def stop(self) -> bool:
        with self._lock:
            if self._thread is None or not self._thread.is_alive():
                return False
            self._state = "stopping"
            self._stop_reason = "Stopped by user."
            self._stop_event.set()
            self._wake_event.set()
            return True

    def wait_for_finish(self, timeout: float | None = None) -> bool:
        thread = self._thread
        if thread is None:
            return True
        thread.join(timeout=timeout)
        return not thread.is_alive()

    def _update_eta(self, remaining_rows: int, settings: AppSettings, current_wait: float = 0.0) -> None:
        if remaining_rows <= 0:
            self._estimated_finish_iso = ""
            return
        avg_delay = (max(3, settings.min_delay_seconds) + max(3, settings.max_delay_seconds)) / 2.0
        extra_delays = max(0, remaining_rows - 1) * avg_delay
        batch_pauses = (max(0, remaining_rows - 1) // max(1, settings.batch_size)) * max(
            0, settings.batch_pause_minutes
        ) * 60
        total_sec = current_wait + extra_delays + batch_pauses
        eta_dt = datetime.now(timezone.utc) + timedelta(seconds=total_sec)
        self._estimated_finish_iso = eta_dt.isoformat(timespec="seconds")

    def _interruptible_wait(
        self,
        duration_seconds: float,
        wait_kind: str,
        remaining_rows: int,
        settings: AppSettings,
    ) -> bool:
        """Wait for duration_seconds, handling Pause/Resume/Stop within < 0.25s.

        Returns True if wait completed, False if stopped.
        """
        if self._sleep_fn is not None and not self._paused:
            self._wait_kind = wait_kind
            self._countdown_seconds = duration_seconds
            self._update_eta(remaining_rows, settings, current_wait=duration_seconds)
            stopped = self._sleep_fn(self._stop_event, duration_seconds)
            self._wait_kind = ""
            self._countdown_seconds = 0.0
            return not stopped and not self._stop_event.is_set()

        remaining = max(0.0, duration_seconds)
        last_tick = self._clock()

        while remaining > 0.0:
            if self._stop_event.is_set():
                self._wait_kind = ""
                self._countdown_seconds = 0.0
                return False

            if self._paused:
                self._wait_kind = wait_kind
                self._countdown_seconds = round(remaining, 1)
                self._wake_event.wait(timeout=0.2)
                self._wake_event.clear()
                last_tick = self._clock()
                continue

            self._wait_kind = wait_kind
            self._countdown_seconds = round(remaining, 1)
            self._update_eta(remaining_rows, settings, current_wait=remaining)

            step = min(0.2, remaining)
            self._wake_event.wait(timeout=step)
            self._wake_event.clear()

            now = self._clock()
            if not self._paused:
                remaining = max(0.0, remaining - (now - last_tick))
            last_tick = now

        self._wait_kind = ""
        self._countdown_seconds = 0.0
        return not self._stop_event.is_set()

    def _wait_while_paused(self) -> bool:
        """Block cleanly while paused. Returns False if stop was requested."""
        while self._paused:
            if self._stop_event.is_set():
                return False
            self._wake_event.wait(timeout=0.2)
            self._wake_event.clear()
        return not self._stop_event.is_set()

    def _run_worker(self, campaign_id: int, sender: MailSender, settings: AppSettings) -> None:
        final_status = "completed"
        final_reason = ""
        sent_this_run = 0

        try:
            with ExecutionKeepAwake():
                sender.initialize_worker()
                try:
                    campaign = self._storage.get_campaign(campaign_id)
                    if campaign is None:
                        return

                    pending_rows = self._storage.get_campaign_rows(campaign_id, status_filter="pending")
                    attachments: list[str] = campaign["attachments"]
                    is_sim = bool(campaign["is_simulation"])
                    save_to_drafts = bool(campaign["save_to_drafts"])
                    keep_signature = bool(campaign["keep_signature"])
                    append_opt_out = bool(campaign["append_opt_out"])
                    opt_out_text = str(campaign["opt_out_text"])
                    greeting_template = str(campaign["greeting_template"])
                    body_html = str(campaign["body_html"])
                    account_id = str(campaign["account_id"])

                    total_pending = len(pending_rows)
                    for idx, raw_row in enumerate(pending_rows):
                        if self._stop_event.is_set():
                            final_status = "stopped"
                            final_reason = self._stop_reason or "Stopped by user."
                            break

                        if not self._wait_while_paused():
                            final_status = "stopped"
                            final_reason = self._stop_reason or "Stopped by user."
                            break

                        # Re-check rolling 24h daily cap before sending (non-draft sends)
                        if not save_to_drafts and (not is_sim or self._daily_cap_count_counts_sim):
                            sent_24h = self._storage.count_sent_last_24h(
                                include_simulation=self._daily_cap_count_counts_sim
                            )
                            if sent_24h >= settings.daily_cap:
                                final_status = "stopped"
                                final_reason = (
                                    f"Daily cap reached ({sent_24h} / {settings.daily_cap} sent in last 24 hours)."
                                )
                                self._last_error = final_reason
                                break

                        row = RecipientRow(
                            row_index=int(raw_row["row_index"]),
                            email=str(raw_row["email"]),
                            subject=str(raw_row["subject"]),
                            salutation=str(raw_row["salutation"]),
                            name=str(raw_row["name"]),
                        )
                        row_db_id = int(raw_row["id"])
                        self._current_email = row.email

                        # Suppression check
                        if self._storage.is_suppressed(row.email):
                            self._storage.mark_row_finished(
                                row_db_id,
                                status="skipped",
                                status_label="Skipped",
                                error_message="Recipient is on the opt-out suppression list.",
                            )
                            continue

                        # Verify attachments still exist before sending
                        missing = [p for p in attachments if not Path(p).expanduser().is_file()]
                        if missing:
                            err_msg = f"Missing attachment file: {missing[0]}"
                            self._storage.mark_row_finished(
                                row_db_id,
                                status="failed",
                                status_label="Failed",
                                error_message=err_msg,
                            )
                            final_status = "stopped"
                            final_reason = err_msg
                            self._last_error = err_msg
                            break

                        # Atomically claim row as 'sending' before invoking MailSender
                        if not self._storage.mark_row_sending(row_db_id):
                            # Guard against ever sending twice to the same row
                            continue

                        rendered = render_email_for_recipient(
                            row,
                            greeting_template,
                            body_html,
                            append_opt_out=append_opt_out,
                            opt_out_text=opt_out_text,
                        )
                        mail_msg = MailMessage(
                            to_email=rendered.to_email,
                            subject=rendered.subject,
                            html_body=rendered.html_body,
                            plain_body=rendered.plain_body,
                            attachments=attachments,
                            inline_images=rendered.inline_images,
                            account_id=account_id,
                            keep_signature=keep_signature,
                            save_to_drafts=save_to_drafts,
                            campaign_id=campaign_id,
                            row_index=row.row_index,
                        )

                        outcome = sender.send_message(mail_msg)

                        if outcome.success:
                            self._storage.mark_row_finished(
                                row_db_id,
                                status="sent",
                                status_label=outcome.status_label,
                                error_message="",
                            )
                            self._consecutive_failures = 0
                            sent_this_run += 1
                        else:
                            logger.warning(
                                "Campaign %s row %s failed (consecutive=%s): %s",
                                campaign_id,
                                row.row_index + 1,
                                self._consecutive_failures + 1,
                                outcome.error,
                            )
                            self._storage.mark_row_finished(
                                row_db_id,
                                status="failed",
                                status_label="Failed",
                                error_message=outcome.error or "Unknown send error",
                            )
                            self._consecutive_failures += 1
                            self._last_error = outcome.error or "Send failed"

                            if outcome.security_blocked:
                                final_status = "stopped"
                                final_reason = outcome.error
                                break

                            if self._consecutive_failures >= MAX_CONSECUTIVE_FAILURES:
                                final_status = "stopped"
                                final_reason = (
                                    f"Stopped automatically after {MAX_CONSECUTIVE_FAILURES} consecutive failures: "
                                    f"{self._last_error}"
                                )
                                break

                        remaining_after = total_pending - idx - 1
                        if remaining_after > 0:
                            # Batch pause or random delay
                            if (
                                sent_this_run > 0
                                and settings.batch_size > 0
                                and (sent_this_run % settings.batch_size == 0)
                                and settings.batch_pause_minutes > 0
                            ):
                                wait_sec = float(settings.batch_pause_minutes * 60)
                                completed_wait = self._interruptible_wait(
                                    wait_sec, "batch_pause", remaining_after, settings
                                )
                            else:
                                wait_sec = compute_random_delay(
                                    settings.min_delay_seconds,
                                    settings.max_delay_seconds,
                                    rng=self._rng,
                                )
                                completed_wait = self._interruptible_wait(
                                    wait_sec, "delay", remaining_after, settings
                                )
                            if not completed_wait:
                                final_status = "stopped"
                                final_reason = self._stop_reason or "Stopped by user."
                                break
                finally:
                    sender.uninitialize_worker()
        except Exception as exc:
            logger.exception("Campaign worker crashed unexpectedly: %s", exc)
            final_status = "stopped"
            final_reason = f"Worker error: {exc}"
            self._last_error = final_reason
        finally:
            self._storage.update_campaign_status(
                campaign_id,
                final_status,
                reason=final_reason,
                finished=(final_status == "completed" or final_status == "stopped"),
            )
            with self._lock:
                self._state = final_status
                self._paused = False
                self._wait_kind = ""
                self._countdown_seconds = 0.0
                self._estimated_finish_iso = ""
                self._current_email = ""
                self._stop_reason = final_reason

    def get_status(self, campaign_id: int | None = None) -> dict[str, Any]:
        """Return live worker + SQLite row status snapshot for UI polling."""
        with self._lock:
            target_id = campaign_id or self._active_campaign_id
            worker_state = self._state
            is_alive = self._thread is not None and self._thread.is_alive()
            paused = self._paused
            wait_kind = self._wait_kind
            countdown = self._countdown_seconds
            eta_iso = self._estimated_finish_iso
            current_email = self._current_email
            consecutive_failures = self._consecutive_failures
            last_error = self._last_error
            stop_reason = self._stop_reason

        campaign = self._storage.get_campaign(target_id) if target_id else None
        rows = self._storage.get_campaign_rows(target_id) if target_id else []

        return {
            "active_campaign_id": target_id,
            "worker_running": is_alive,
            "state": worker_state if is_alive else (campaign["status"] if campaign else "idle"),
            "paused": paused,
            "wait_kind": wait_kind,
            "countdown_seconds": countdown,
            "estimated_finish_iso": eta_iso,
            "current_email": current_email,
            "consecutive_failures": consecutive_failures,
            "last_error": last_error,
            "stop_reason": stop_reason or (campaign.get("status_reason", "") if campaign else ""),
            "campaign": campaign,
            "rows": rows,
        }
