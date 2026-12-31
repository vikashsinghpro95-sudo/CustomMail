"""SQLite persistence layer for CutomMail."""

from __future__ import annotations

import json
import sqlite3
import sys
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterator

from app.merge import sanitize_subject
from app.models import VALID_SCREENS, AppSettings, CampaignDraft, RecipientRow, is_simulation_forced
from app.paths import get_db_path


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


class Storage:
    """Thread-safe SQLite store for settings, drafts, campaigns, history, and suppression list."""

    SCHEMA_VERSION = 2

    def __init__(self, db_path: Path | None = None, platform_name: str | None = None) -> None:
        self.db_path = (db_path or get_db_path()).resolve()
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.platform_name = platform_name or sys.platform
        self.init_db()

    @contextmanager
    def _connect(self) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(self.db_path, timeout=15.0)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA journal_mode=WAL")
            conn.execute("PRAGMA foreign_keys=ON")
            yield conn
            conn.commit()
        except Exception:
            conn.rollback()
            raise
        finally:
            conn.close()

    def init_db(self) -> None:
        """Create/upgrade tables and seed defaults if missing."""
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS app_state (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS draft_state (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS campaigns (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    created_at TEXT NOT NULL,
                    started_at TEXT,
                    finished_at TEXT,
                    status TEXT NOT NULL,
                    status_reason TEXT NOT NULL DEFAULT '',
                    mode TEXT NOT NULL,
                    mode_label TEXT NOT NULL,
                    is_simulation INTEGER NOT NULL DEFAULT 0,
                    save_to_drafts INTEGER NOT NULL DEFAULT 0,
                    account_id TEXT NOT NULL DEFAULT '',
                    account_name TEXT NOT NULL DEFAULT '',
                    greeting_template TEXT NOT NULL DEFAULT '',
                    body_html TEXT NOT NULL DEFAULT '',
                    attachments_json TEXT NOT NULL DEFAULT '[]',
                    append_opt_out INTEGER NOT NULL DEFAULT 1,
                    opt_out_text TEXT NOT NULL DEFAULT '',
                    keep_signature INTEGER NOT NULL DEFAULT 1,
                    total_rows INTEGER NOT NULL DEFAULT 0
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS campaign_rows (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    campaign_id INTEGER NOT NULL REFERENCES campaigns(id) ON DELETE CASCADE,
                    row_index INTEGER NOT NULL,
                    email TEXT NOT NULL,
                    subject TEXT NOT NULL,
                    salutation TEXT NOT NULL,
                    name TEXT NOT NULL,
                    status TEXT NOT NULL,
                    status_label TEXT NOT NULL DEFAULT 'Pending',
                    error_message TEXT NOT NULL DEFAULT '',
                    started_at TEXT,
                    finished_at TEXT,
                    UNIQUE(campaign_id, row_index)
                )
                """
            )
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_campaign_rows_campaign_status
                ON campaign_rows(campaign_id, status)
                """
            )
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_campaign_rows_finished_status
                ON campaign_rows(status, finished_at)
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS suppression_list (
                    email_lower TEXT PRIMARY KEY,
                    email_display TEXT NOT NULL,
                    reason TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(f"PRAGMA user_version = {self.SCHEMA_VERSION}")

            now = utc_now_iso()
            defaults = AppSettings.defaults(self.platform_name).to_dict()
            for key, value in defaults.items():
                conn.execute(
                    """
                    INSERT OR IGNORE INTO settings (key, value, updated_at)
                    VALUES (?, ?, ?)
                    """,
                    (key, json.dumps(value), now),
                )

            conn.execute(
                """
                INSERT OR IGNORE INTO app_state (key, value, updated_at)
                VALUES (?, ?, ?)
                """,
                ("last_screen", json.dumps("recipients"), now),
            )

    # ------------------------------------------------------------------
    # Settings & UI State
    # ------------------------------------------------------------------

    def get_settings(self) -> AppSettings:
        """Load persisted settings, falling back to safe defaults for missing keys."""
        with self._connect() as conn:
            rows = conn.execute("SELECT key, value FROM settings").fetchall()

        raw: dict[str, Any] = {}
        for row in rows:
            try:
                raw[row["key"]] = json.loads(row["value"])
            except json.JSONDecodeError:
                continue

        settings, errors = AppSettings.from_payload(
            raw,
            current=AppSettings.defaults(self.platform_name),
            platform_name=self.platform_name,
        )
        if errors:
            return AppSettings.defaults(self.platform_name)

        if is_simulation_forced(self.platform_name):
            settings.simulation_mode = True
        return settings

    def save_settings(self, settings: AppSettings) -> AppSettings:
        """Persist validated settings to SQLite."""
        if is_simulation_forced(self.platform_name):
            settings.simulation_mode = True

        output_dir = Path(settings.simulation_output_dir).expanduser()
        output_dir.mkdir(parents=True, exist_ok=True)
        settings.simulation_output_dir = str(output_dir.resolve())

        now = utc_now_iso()
        payload = settings.to_dict()
        with self._connect() as conn:
            for key, value in payload.items():
                conn.execute(
                    """
                    INSERT INTO settings (key, value, updated_at)
                    VALUES (?, ?, ?)
                    ON CONFLICT(key) DO UPDATE SET
                        value = excluded.value,
                        updated_at = excluded.updated_at
                    """,
                    (key, json.dumps(value), now),
                )
        return settings

    def reset_settings(self) -> AppSettings:
        """Reset all settings back to platform defaults."""
        defaults = AppSettings.defaults(self.platform_name)
        return self.save_settings(defaults)

    def get_last_screen(self) -> str:
        """Return the last active screen id."""
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM app_state WHERE key = 'last_screen'"
            ).fetchone()
        if not row:
            return "recipients"
        try:
            screen = json.loads(row["value"])
        except json.JSONDecodeError:
            return "recipients"
        return screen if screen in VALID_SCREENS else "recipients"

    def set_last_screen(self, screen: str) -> str:
        """Persist the active screen id."""
        if screen not in VALID_SCREENS:
            raise ValueError(f"Invalid screen id: {screen!r}")
        now = utc_now_iso()
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO app_state (key, value, updated_at)
                VALUES ('last_screen', ?, ?)
                ON CONFLICT(key) DO UPDATE SET
                    value = excluded.value,
                    updated_at = excluded.updated_at
                """,
                (json.dumps(screen), now),
            )
        return screen

    def get_ui_state(self) -> dict[str, Any]:
        """Return UI shell state stored across launches."""
        return {
            "last_screen": self.get_last_screen(),
        }

    # ------------------------------------------------------------------
    # Working Campaign Draft
    # ------------------------------------------------------------------

    def get_draft(self) -> CampaignDraft:
        settings = self.get_settings()
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM draft_state WHERE key = 'current_draft'"
            ).fetchone()
        if not row:
            return CampaignDraft(append_opt_out=settings.append_opt_out)
        try:
            data = json.loads(row["value"])
            if isinstance(data, dict):
                return CampaignDraft.from_dict(data, default_opt_out=settings.append_opt_out)
        except json.JSONDecodeError:
            pass
        return CampaignDraft(append_opt_out=settings.append_opt_out)

    def save_draft(self, draft: CampaignDraft) -> CampaignDraft:
        now = utc_now_iso()
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO draft_state (key, value, updated_at)
                VALUES ('current_draft', ?, ?)
                ON CONFLICT(key) DO UPDATE SET
                    value = excluded.value,
                    updated_at = excluded.updated_at
                """,
                (json.dumps(draft.to_dict()), now),
            )
        return draft

    # ------------------------------------------------------------------
    # Suppression List
    # ------------------------------------------------------------------

    def list_suppressed(self, query: str = "") -> list[dict[str, Any]]:
        q = query.strip().lower()
        with self._connect() as conn:
            if q:
                rows = conn.execute(
                    """
                    SELECT email_lower, email_display, reason, created_at
                    FROM suppression_list
                    WHERE email_lower LIKE ? OR LOWER(reason) LIKE ?
                    ORDER BY created_at DESC, email_lower ASC
                    """,
                    (f"%{q}%", f"%{q}%"),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT email_lower, email_display, reason, created_at
                    FROM suppression_list
                    ORDER BY created_at DESC, email_lower ASC
                    """
                ).fetchall()
        return [dict(r) for r in rows]

    def get_suppressed_set(self) -> set[str]:
        with self._connect() as conn:
            rows = conn.execute("SELECT email_lower FROM suppression_list").fetchall()
        return {r["email_lower"] for r in rows}

    def is_suppressed(self, email: str) -> bool:
        cleaned = (email or "").strip().lower()
        if not cleaned:
            return False
        with self._connect() as conn:
            row = conn.execute(
                "SELECT 1 FROM suppression_list WHERE email_lower = ?",
                (cleaned,),
            ).fetchone()
        return row is not None

    def add_suppressed(self, emails: list[str], reason: str = "Opted out") -> int:
        now = utc_now_iso()
        added = 0
        with self._connect() as conn:
            for raw in emails:
                cleaned = (raw or "").strip()
                if not cleaned:
                    continue
                lower = cleaned.lower()
                cur = conn.execute(
                    """
                    INSERT INTO suppression_list (email_lower, email_display, reason, created_at)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(email_lower) DO UPDATE SET
                        reason = CASE WHEN excluded.reason != '' THEN excluded.reason ELSE suppression_list.reason END
                    """,
                    (lower, cleaned, reason.strip(), now),
                )
                if cur.rowcount:
                    added += 1
        return added

    def remove_suppressed(self, email: str) -> bool:
        cleaned = (email or "").strip().lower()
        with self._connect() as conn:
            cur = conn.execute(
                "DELETE FROM suppression_list WHERE email_lower = ?",
                (cleaned,),
            )
            return cur.rowcount > 0

    # ------------------------------------------------------------------
    # Campaigns, Rows, Crash Recovery & Rolling 24h Cap
    # ------------------------------------------------------------------

    def create_campaign(
        self,
        *,
        rows: list[RecipientRow],
        greeting_template: str,
        body_html: str,
        attachments: list[str],
        append_opt_out: bool,
        opt_out_text: str,
        keep_signature: bool,
        mode: str,
        mode_label: str,
        is_simulation: bool,
        save_to_drafts: bool,
        account_id: str,
        account_name: str,
    ) -> int:
        now = utc_now_iso()
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO campaigns (
                    created_at, started_at, status, mode, mode_label,
                    is_simulation, save_to_drafts, account_id, account_name,
                    greeting_template, body_html, attachments_json,
                    append_opt_out, opt_out_text, keep_signature, total_rows
                )
                VALUES (?, ?, 'running', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    now,
                    now,
                    mode,
                    mode_label,
                    1 if is_simulation else 0,
                    1 if save_to_drafts else 0,
                    account_id,
                    account_name,
                    greeting_template,
                    body_html,
                    json.dumps(attachments),
                    1 if append_opt_out else 0,
                    opt_out_text,
                    1 if keep_signature else 0,
                    len(rows),
                ),
            )
            campaign_id = int(cur.lastrowid)
            for row in rows:
                conn.execute(
                    """
                    INSERT INTO campaign_rows (
                        campaign_id, row_index, email, subject, salutation, name,
                        status, status_label, error_message
                    )
                    VALUES (?, ?, ?, ?, ?, ?, 'pending', 'Pending', '')
                    """,
                    (
                        campaign_id,
                        row.row_index,
                        row.email,
                        row.subject,
                        row.salutation,
                        row.name,
                    ),
                )
        return campaign_id

    def get_campaign(self, campaign_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            camp = conn.execute(
                "SELECT * FROM campaigns WHERE id = ?",
                (campaign_id,),
            ).fetchone()
            if not camp:
                return None
            counts = conn.execute(
                """
                SELECT
                    COUNT(*) AS total,
                    SUM(CASE WHEN status = 'pending' THEN 1 ELSE 0 END) AS pending_count,
                    SUM(CASE WHEN status = 'sending' THEN 1 ELSE 0 END) AS sending_count,
                    SUM(CASE WHEN status = 'sent' THEN 1 ELSE 0 END) AS sent_count,
                    SUM(CASE WHEN status = 'failed' THEN 1 ELSE 0 END) AS failed_count,
                    SUM(CASE WHEN status = 'skipped' THEN 1 ELSE 0 END) AS skipped_count,
                    SUM(CASE WHEN status = 'unknown' THEN 1 ELSE 0 END) AS unknown_count
                FROM campaign_rows
                WHERE campaign_id = ?
                """,
                (campaign_id,),
            ).fetchone()

        result = dict(camp)
        result["attachments"] = json.loads(result.pop("attachments_json", "[]") or "[]")
        result["is_simulation"] = bool(result["is_simulation"])
        result["save_to_drafts"] = bool(result["save_to_drafts"])
        result["append_opt_out"] = bool(result["append_opt_out"])
        result["keep_signature"] = bool(result["keep_signature"])
        if counts:
            for k in (
                "pending_count",
                "sending_count",
                "sent_count",
                "failed_count",
                "skipped_count",
                "unknown_count",
            ):
                result[k] = int(counts[k] or 0)
        return result

    def get_campaign_rows(self, campaign_id: int, status_filter: str | None = None) -> list[dict[str, Any]]:
        with self._connect() as conn:
            if status_filter:
                rows = conn.execute(
                    """
                    SELECT * FROM campaign_rows
                    WHERE campaign_id = ? AND status = ?
                    ORDER BY row_index ASC
                    """,
                    (campaign_id, status_filter),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT * FROM campaign_rows
                    WHERE campaign_id = ?
                    ORDER BY row_index ASC
                    """,
                    (campaign_id,),
                ).fetchall()
        return [dict(r) for r in rows]

    def update_campaign_status(
        self,
        campaign_id: int,
        status: str,
        reason: str = "",
        finished: bool = False,
    ) -> None:
        now = utc_now_iso()
        with self._connect() as conn:
            if finished:
                conn.execute(
                    """
                    UPDATE campaigns
                    SET status = ?, status_reason = ?, finished_at = ?
                    WHERE id = ?
                    """,
                    (status, reason, now, campaign_id),
                )
            else:
                conn.execute(
                    """
                    UPDATE campaigns
                    SET status = ?, status_reason = ?
                    WHERE id = ?
                    """,
                    (status, reason, campaign_id),
                )

    def mark_row_sending(self, row_id: int) -> bool:
        """Atomically transition a pending row to sending. Returns False if already claimed/sent."""
        now = utc_now_iso()
        with self._connect() as conn:
            cur = conn.execute(
                """
                UPDATE campaign_rows
                SET status = 'sending', status_label = 'Sending', started_at = ?
                WHERE id = ? AND status = 'pending'
                """,
                (now, row_id),
            )
            return cur.rowcount == 1

    def mark_row_finished(
        self,
        row_id: int,
        *,
        status: str,
        status_label: str,
        error_message: str = "",
    ) -> None:
        now = utc_now_iso()
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE campaign_rows
                SET status = ?, status_label = ?, error_message = ?, finished_at = ?
                WHERE id = ?
                """,
                (status, status_label, error_message, now, row_id),
            )

    def recover_interrupted_campaigns(self) -> list[dict[str, Any]]:
        """Mark interrupted running/paused campaigns and flag mid-flight 'sending' rows as unknown."""
        now = utc_now_iso()
        recovered_ids: list[int] = []
        with self._connect() as conn:
            stale_campaigns = conn.execute(
                "SELECT id FROM campaigns WHERE status IN ('running', 'paused') ORDER BY id DESC"
            ).fetchall()
            for camp in stale_campaigns:
                cid = int(camp["id"])
                recovered_ids.append(cid)
                conn.execute(
                    """
                    UPDATE campaign_rows
                    SET status = 'unknown',
                        status_label = 'Unknown, check Sent Items',
                        error_message = 'App closed mid-send; verify Sent Items before retrying.',
                        finished_at = ?
                    WHERE campaign_id = ? AND status = 'sending'
                    """,
                    (now, cid),
                )
                conn.execute(
                    """
                    UPDATE campaigns
                    SET status = 'interrupted',
                        status_reason = 'App exited before campaign finished.'
                    WHERE id = ?
                    """,
                    (cid,),
                )
        return [c for c in (self.get_campaign(cid) for cid in recovered_ids) if c is not None]

    def get_interrupted_campaigns(self) -> list[dict[str, Any]]:
        """Return campaigns currently awaiting user resume/dismiss after recovery."""
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT id FROM campaigns
                WHERE status = 'interrupted'
                ORDER BY id DESC
                """
            ).fetchall()
        results: list[dict[str, Any]] = []
        for r in rows:
            camp = self.get_campaign(int(r["id"]))
            if camp and camp.get("pending_count", 0) > 0:
                results.append(camp)
        return results

    def dismiss_interrupted_campaign(self, campaign_id: int) -> None:
        self.update_campaign_status(
            campaign_id,
            status="stopped",
            reason="Dismissed after interruption",
            finished=True,
        )

    def list_campaigns(self, limit: int = 100) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id FROM campaigns ORDER BY id DESC LIMIT ?",
                (limit,),
            ).fetchall()
        return [c for c in (self.get_campaign(int(r["id"])) for r in rows) if c is not None]

    def count_sent_last_24h(
        self,
        *,
        include_simulation: bool = False,
        reference_time: datetime | None = None,
    ) -> int:
        """Count handed-to-Outlook sends across all campaigns within the rolling 24-hour window."""
        ref = reference_time or datetime.now(timezone.utc)
        cutoff = (ref - timedelta(hours=24)).isoformat(timespec="seconds")
        with self._connect() as conn:
            if include_simulation:
                row = conn.execute(
                    """
                    SELECT COUNT(*) AS cnt
                    FROM campaign_rows r
                    JOIN campaigns c ON c.id = r.campaign_id
                    WHERE r.status = 'sent'
                      AND c.save_to_drafts = 0
                      AND r.finished_at >= ?
                    """,
                    (cutoff,),
                ).fetchone()
            else:
                row = conn.execute(
                    """
                    SELECT COUNT(*) AS cnt
                    FROM campaign_rows r
                    JOIN campaigns c ON c.id = r.campaign_id
                    WHERE r.status = 'sent'
                      AND c.save_to_drafts = 0
                      AND c.is_simulation = 0
                      AND r.finished_at >= ?
                    """,
                    (cutoff,),
                ).fetchone()
        return int(row["cnt"] if row else 0)

    def find_previously_sent_subject_pairs(
        self,
        rows: list[RecipientRow],
        *,
        include_simulation: bool = False,
    ) -> list[dict[str, Any]]:
        """Return rows whose (email, subject) pair already succeeded in an earlier campaign."""
        with self._connect() as conn:
            if include_simulation:
                sent_rows = conn.execute(
                    """
                    SELECT LOWER(TRIM(r.email)) AS email_l, r.subject, r.finished_at, r.campaign_id
                    FROM campaign_rows r
                    JOIN campaigns c ON c.id = r.campaign_id
                    WHERE r.status = 'sent' AND c.save_to_drafts = 0
                    """
                ).fetchall()
            else:
                sent_rows = conn.execute(
                    """
                    SELECT LOWER(TRIM(r.email)) AS email_l, r.subject, r.finished_at, r.campaign_id
                    FROM campaign_rows r
                    JOIN campaigns c ON c.id = r.campaign_id
                    WHERE r.status = 'sent' AND c.save_to_drafts = 0 AND c.is_simulation = 0
                    """
                ).fetchall()

        seen_pairs: dict[tuple[str, str], dict[str, Any]] = {}
        for sr in sent_rows:
            key = (sr["email_l"], sanitize_subject(sr["subject"]).lower())
            seen_pairs[key] = {
                "campaign_id": sr["campaign_id"],
                "finished_at": sr["finished_at"],
            }

        matches: list[dict[str, Any]] = []
        for r in rows:
            if not r.email or not r.subject:
                continue
            key = (r.email.strip().lower(), sanitize_subject(r.subject).lower())
            if key in seen_pairs:
                matches.append(
                    {
                        "row": r.row_index,
                        "email": r.email,
                        "subject": r.subject,
                        "previous_campaign_id": seen_pairs[key]["campaign_id"],
                        "previous_finished_at": seen_pairs[key]["finished_at"],
                    }
                )
        return matches
