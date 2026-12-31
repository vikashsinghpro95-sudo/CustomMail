"""pywebview JavaScript bridge API for CutomMail."""

from __future__ import annotations

import base64
import logging
import mimetypes
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

from app import __app_name__, __version__
from app.importer import (
    apply_import_mapping,
    create_blank_template,
    export_campaign_history_xlsx,
    export_recipients_file,
    inspect_import_file,
)
from app.merge import render_email_for_recipient, sanitize_subject
from app.models import VALID_SCREENS, AppSettings, CampaignDraft, RecipientRow, is_simulation_forced
from app.paths import get_data_dir, get_logs_dir
from app.queue import CampaignWorkerManager
from app.senders.base import MailMessage, MailSender
from app.senders.factory import create_mail_sender
from app.storage import Storage
from app.validation import (
    estimate_duration_seconds,
    find_broken_greeting_rows,
    find_unresolved_placeholders,
    inspect_attachments,
    is_valid_email,
    normalize_rows,
    validate_recipients,
)

logger = logging.getLogger("cutommail.api")


class BridgeAPI:
    """Methods exposed to the frontend via window.pywebview.api.

    All internal attributes and helper methods are prefixed with '_' so pywebview
    never serializes or exposes internal references to JavaScript.
    """

    def __init__(
        self,
        storage: Storage,
        log_path: Path | None = None,
        platform_name: str | None = None,
        sender_factory: Any = None,
        worker: CampaignWorkerManager | None = None,
    ) -> None:
        self._storage = storage
        self._log_path = log_path or (get_logs_dir() / "cutommail.log")
        self._platform = platform_name or sys.platform
        self._window: Any = None
        self._sender_factory = sender_factory or create_mail_sender
        self._worker = worker or CampaignWorkerManager(storage=storage)
        self._recovered_on_boot = self._storage.recover_interrupted_campaigns()

    def _set_window(self, window: Any) -> None:
        self._window = window

    def _shutdown(self) -> None:
        """Stop any running background worker cleanly before process exit."""
        if self._worker.is_running():
            self._worker.stop()
            self._worker.wait_for_finish(timeout=2.5)

    def _platform_info(self) -> dict[str, Any]:
        forced_sim = is_simulation_forced(self._platform)
        if self._platform == "darwin":
            label = "macOS (Outlook for Mac Legacy & Simulation)"
        elif self._platform == "win32":
            label = "Windows (Outlook Classic & Simulation)"
        else:
            label = f"{self._platform} (Simulation only)"
        return {
            "platform": self._platform,
            "is_macos": self._platform == "darwin",
            "is_windows": self._platform == "win32",
            "simulation_forced": forced_sim,
            "platform_label": label,
        }

    def _get_sender(self, settings: AppSettings | None = None) -> MailSender:
        cfg = settings or self._storage.get_settings()
        return self._sender_factory(cfg, self._platform)

    def _daily_usage_info(self, settings: AppSettings | None = None) -> dict[str, Any]:
        cfg = settings or self._storage.get_settings()
        used = self._storage.count_sent_last_24h(include_simulation=False)
        remaining = max(0, cfg.daily_cap - used)
        return {
            "used_24h": used,
            "daily_cap": cfg.daily_cap,
            "remaining": remaining,
        }

    def _build_draft_from_payload(self, payload: dict[str, Any] | None) -> CampaignDraft:
        settings = self._storage.get_settings()
        if payload is None:
            return self._storage.get_draft()
        return CampaignDraft.from_dict(payload, default_opt_out=settings.append_opt_out)

    # ------------------------------------------------------------------
    # Bootstrap & Settings
    # ------------------------------------------------------------------

    def ping(self) -> dict[str, Any]:
        return {
            "ok": True,
            "app_name": __app_name__,
            "version": __version__,
        }

    def get_app_bootstrap(self) -> dict[str, Any]:
        settings = self._storage.get_settings()
        ui_state = self._storage.get_ui_state()
        draft = self._storage.get_draft()
        interrupted = self._storage.get_interrupted_campaigns()
        suppressed_count = len(self._storage.get_suppressed_set())

        return {
            "ok": True,
            "app_name": __app_name__,
            "version": __version__,
            "platform": self._platform_info(),
            "settings": settings.to_dict(),
            "ui_state": ui_state,
            "draft": draft.to_dict(),
            "interrupted_campaigns": interrupted,
            "recovered_on_boot": self._recovered_on_boot,
            "suppressed_count": suppressed_count,
            "daily_usage": self._daily_usage_info(settings),
            "worker_status": self._worker.get_status(),
            "paths": {
                "data_dir": str(self._storage.db_path.parent),
                "db_path": str(self._storage.db_path),
                "log_path": str(self._log_path),
            },
        }

    def get_settings(self) -> dict[str, Any]:
        settings = self._storage.get_settings()
        return {
            "ok": True,
            "settings": settings.to_dict(),
            "platform": self._platform_info(),
            "daily_usage": self._daily_usage_info(settings),
        }

    def update_settings(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not isinstance(payload, dict):
            return {"ok": False, "message": "Invalid settings payload.", "errors": {}}

        current = self._storage.get_settings()
        candidate, errors = AppSettings.from_payload(
            payload,
            current=current,
            platform_name=self._platform,
        )
        if errors:
            return {
                "ok": False,
                "message": "Please correct the highlighted settings.",
                "errors": errors,
            }

        try:
            saved = self._storage.save_settings(candidate)
        except OSError as exc:
            logger.warning("Failed to save settings: %s", exc)
            return {
                "ok": False,
                "message": f"Could not create simulation folder: {exc}",
                "errors": {"simulation_output_dir": "Folder path is not writable."},
            }

        logger.info(
            "Settings updated (theme=%s, simulation_mode=%s)",
            saved.theme,
            saved.simulation_mode,
        )
        return {
            "ok": True,
            "settings": saved.to_dict(),
            "platform": self._platform_info(),
            "daily_usage": self._daily_usage_info(saved),
        }

    def reset_settings(self) -> dict[str, Any]:
        saved = self._storage.reset_settings()
        logger.info("Settings reset to defaults")
        return {
            "ok": True,
            "settings": saved.to_dict(),
            "platform": self._platform_info(),
            "daily_usage": self._daily_usage_info(saved),
        }

    def set_active_screen(self, screen: str) -> dict[str, Any]:
        if screen not in VALID_SCREENS:
            return {"ok": False, "message": f"Unknown screen '{screen}'."}
        saved = self._storage.set_last_screen(screen)
        return {"ok": True, "screen": saved}

    def choose_simulation_folder(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        try:
            import webview

            dialog_type = webview.FileDialog.FOLDER if hasattr(webview, "FileDialog") else webview.FOLDER_DIALOG
            current = self._storage.get_settings()
            start_dir = current.simulation_output_dir or str(get_data_dir())
            result = self._window.create_file_dialog(dialog_type, directory=start_dir)
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        chosen_raw = result[0] if isinstance(result, (list, tuple)) else result
        chosen = str(Path(chosen_raw).expanduser().resolve())
        current = self._storage.get_settings()
        current.simulation_output_dir = chosen
        saved = self._storage.save_settings(current)
        return {"ok": True, "cancelled": False, "path": chosen, "settings": saved.to_dict()}

    def open_data_folder(self) -> dict[str, Any]:
        folder = self._storage.db_path.parent
        try:
            if self._platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            elif self._platform == "win32":
                os.startfile(str(folder))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except Exception as exc:
            return {"ok": False, "message": f"Could not open folder: {exc}"}
        return {"ok": True, "path": str(folder)}

    # ------------------------------------------------------------------
    # Draft, Grid Validation, Import & Export
    # ------------------------------------------------------------------

    def get_draft(self) -> dict[str, Any]:
        draft = self._storage.get_draft()
        suppressed = self._storage.get_suppressed_set()
        validation = validate_recipients(draft.rows, suppressed_emails=suppressed)
        settings = self._storage.get_settings()
        attachments_info = inspect_attachments(draft.attachments, settings.attachment_warn_mb)
        return {
            "ok": True,
            "draft": draft.to_dict(),
            "validation": validation,
            "attachments": attachments_info,
        }

    def save_draft(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not isinstance(payload, dict):
            return {"ok": False, "message": "Invalid draft payload."}
        draft = self._build_draft_from_payload(payload)
        saved = self._storage.save_draft(draft)
        suppressed = self._storage.get_suppressed_set()
        validation = validate_recipients(saved.rows, suppressed_emails=suppressed)
        settings = self._storage.get_settings()
        attachments_info = inspect_attachments(saved.attachments, settings.attachment_warn_mb)
        return {
            "ok": True,
            "draft": saved.to_dict(),
            "validation": validation,
            "attachments": attachments_info,
        }

    def validate_recipients_data(self, rows: list[Any]) -> dict[str, Any]:
        suppressed = self._storage.get_suppressed_set()
        return {
            "ok": True,
            "validation": validate_recipients(rows or [], suppressed_emails=suppressed),
        }

    def choose_import_file(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        try:
            import webview

            dialog_type = webview.FileDialog.OPEN if hasattr(webview, "FileDialog") else webview.OPEN_DIALOG
            result = self._window.create_file_dialog(
                dialog_type,
                allow_multiple=False,
                file_types=("Spreadsheets (*.xlsx;*.csv)", "All files (*.*)"),
            )
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        chosen_raw = result[0] if isinstance(result, (list, tuple)) else result
        try:
            info = inspect_import_file(chosen_raw)
            return {"ok": True, "cancelled": False, **info}
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

    def apply_import(
        self,
        file_path: str,
        mapping: dict[str, Any],
        has_header: bool = True,
    ) -> dict[str, Any]:
        try:
            rows = apply_import_mapping(file_path, mapping, has_header=bool(has_header))
            suppressed = self._storage.get_suppressed_set()
            validation = validate_recipients(rows, suppressed_emails=suppressed)
            return {
                "ok": True,
                "rows": rows,
                "count": len(rows),
                "validation": validation,
            }
        except Exception as exc:
            return {"ok": False, "message": str(exc)}

    def export_recipients_dialog(self, rows: list[Any]) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        try:
            import webview

            dialog_type = webview.FileDialog.SAVE if hasattr(webview, "FileDialog") else webview.SAVE_DIALOG
            result = self._window.create_file_dialog(
                dialog_type,
                save_filename="cutommail_recipients.xlsx",
                file_types=("Excel Workbook (*.xlsx)", "CSV File (*.csv)"),
            )
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        target = result[0] if isinstance(result, (list, tuple)) else result
        try:
            norm = [r.to_list() for r in normalize_rows(rows or [])]
            saved_path = export_recipients_file(target, norm)
            return {"ok": True, "cancelled": False, "path": str(saved_path)}
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

    def save_blank_template_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        try:
            import webview

            dialog_type = webview.FileDialog.SAVE if hasattr(webview, "FileDialog") else webview.SAVE_DIALOG
            result = self._window.create_file_dialog(
                dialog_type,
                save_filename="cutommail_template.xlsx",
                file_types=("Excel Workbook (*.xlsx)",),
            )
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        target = result[0] if isinstance(result, (list, tuple)) else result
        try:
            saved_path = create_blank_template(target)
            return {"ok": True, "cancelled": False, "path": str(saved_path)}
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

    def choose_attachments_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        try:
            import webview

            dialog_type = webview.FileDialog.OPEN if hasattr(webview, "FileDialog") else webview.OPEN_DIALOG
            result = self._window.create_file_dialog(dialog_type, allow_multiple=True)
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        chosen_list = list(result) if isinstance(result, (list, tuple)) else [result]
        settings = self._storage.get_settings()
        info = inspect_attachments(chosen_list, warn_threshold_mb=settings.attachment_warn_mb)
        return {"ok": True, "cancelled": False, **info}

    def save_dropped_attachments(self, files_payload: list[dict[str, Any]]) -> dict[str, Any]:
        """Persist files dropped onto the WebView into app data so MailSender can attach by path."""
        drop_dir = self._storage.db_path.parent / "dropped_attachments"
        drop_dir.mkdir(parents=True, exist_ok=True)
        saved_paths: list[str] = []
        for item in files_payload or []:
            name = Path(str(item.get("name") or "attachment")).name
            b64_data = str(item.get("data_base64") or "")
            if not name or not b64_data:
                continue
            raw_bytes = base64.b64decode(b64_data)
            target = drop_dir / name
            counter = 1
            while target.exists() and target.read_bytes() != raw_bytes:
                target = drop_dir / f"{target.stem}_{counter}{target.suffix}"
                counter += 1
            if not target.exists():
                target.write_bytes(raw_bytes)
            saved_paths.append(str(target.resolve()))
        settings = self._storage.get_settings()
        info = inspect_attachments(saved_paths, warn_threshold_mb=settings.attachment_warn_mb)
        return {"ok": True, **info}

    def inspect_attachment_paths(self, paths: list[str]) -> dict[str, Any]:
        settings = self._storage.get_settings()
        info = inspect_attachments(paths or [], warn_threshold_mb=settings.attachment_warn_mb)
        return {"ok": True, **info}

    def choose_inline_image_dialog(self) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        try:
            import webview

            dialog_type = webview.FileDialog.OPEN if hasattr(webview, "FileDialog") else webview.OPEN_DIALOG
            result = self._window.create_file_dialog(
                dialog_type,
                allow_multiple=False,
                file_types=("Images (*.png;*.jpg;*.jpeg;*.gif;*.webp)",),
            )
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        chosen_raw = result[0] if isinstance(result, (list, tuple)) else result
        img_path = Path(chosen_raw).expanduser().resolve()
        if not img_path.is_file():
            return {"ok": False, "cancelled": False, "message": "Selected image does not exist."}

        mime, _ = mimetypes.guess_type(str(img_path))
        if not mime or not mime.startswith("image/"):
            mime = "image/png"
        b64 = base64.b64encode(img_path.read_bytes()).decode("ascii")
        return {
            "ok": True,
            "cancelled": False,
            "data_uri": f"data:{mime};base64,{b64}",
            "name": img_path.name,
        }

    # ------------------------------------------------------------------
    # Review, Preview, Pre-flight & Test Send
    # ------------------------------------------------------------------

    def check_sender_availability(self, allow_launch: bool = True) -> dict[str, Any]:
        settings = self._storage.get_settings()
        sender = self._get_sender(settings)
        try:
            if hasattr(sender, "check_availability"):
                import inspect

                sig = inspect.signature(sender.check_availability)
                if "allow_launch" in sig.parameters:
                    avail = sender.check_availability(allow_launch=allow_launch)  # type: ignore[call-arg]
                else:
                    avail = sender.check_availability()
            else:
                avail = sender.check_availability()
            return {"ok": True, **avail.to_dict()}
        except Exception as exc:
            logger.exception("Sender availability check failed: %s", exc)
            return {
                "ok": False,
                "available": False,
                "mode": "unknown",
                "mode_label": "Unavailable",
                "message": str(exc),
                "detail": "",
                "accounts": [],
                "supports_drafts": True,
                "supports_accounts": False,
            }

    def preview_recipient(self, payload: dict[str, Any], row_index: int = 0) -> dict[str, Any]:
        draft = self._build_draft_from_payload(payload)
        self._storage.save_draft(draft)
        settings = self._storage.get_settings()

        rows = normalize_rows(draft.rows)
        if not rows:
            return {"ok": False, "message": "Add at least one recipient row to preview."}

        clamped_idx = max(0, min(len(rows) - 1, int(row_index)))
        row = rows[clamped_idx]
        rendered = render_email_for_recipient(
            row,
            draft.greeting_template,
            draft.body_html,
            append_opt_out=draft.append_opt_out,
            opt_out_text=settings.opt_out_text,
        )
        attachments_info = inspect_attachments(draft.attachments, settings.attachment_warn_mb)
        return {
            "ok": True,
            "row_index": clamped_idx,
            "total_rows": len(rows),
            "recipient": row.to_dict(),
            "to_email": rendered.to_email,
            "subject": rendered.subject,
            "preview_html": rendered.preview_html,
            "cid_html": rendered.html_body,
            "plain_body": rendered.plain_body,
            "inline_images_count": len(rendered.inline_images),
            "attachments": attachments_info,
        }

    def run_preflight(
        self,
        payload: dict[str, Any] | None = None,
        allow_launch_outlook: bool = True,
    ) -> dict[str, Any]:
        settings = self._storage.get_settings()
        draft = self._build_draft_from_payload(payload)
        if payload is not None:
            self._storage.save_draft(draft)

        rows = normalize_rows(draft.rows)
        suppressed = self._storage.get_suppressed_set()
        validation = validate_recipients(draft.rows, suppressed_emails=suppressed)
        broken_greetings = find_broken_greeting_rows(rows, draft.greeting_template)

        # Check placeholders in greeting, body, and all row subjects
        subject_texts = [r.subject for r in rows]
        unresolved = find_unresolved_placeholders(
            draft.greeting_template,
            draft.body_html,
            *subject_texts,
        )

        # Check body not completely empty (strip tags & whitespace)
        plain_body_check = re.sub(r"<[^>]+>", "", draft.body_html or "").replace("&nbsp;", " ").strip()
        has_inline_img = "<img" in (draft.body_html or "").lower()
        body_empty = not plain_body_check and not has_inline_img and not draft.greeting_template.strip()

        attachments_info = inspect_attachments(draft.attachments, settings.attachment_warn_mb)
        sender_info = self.check_sender_availability(allow_launch=allow_launch_outlook)

        # Duplicate email+subject previously sent warning
        active_valid_rows = [
            r
            for r in rows
            if not r.is_completely_empty() and r.email and is_valid_email(r.email) and r.subject
        ]
        prev_sent_matches = self._storage.find_previously_sent_subject_pairs(
            active_valid_rows,
            include_simulation=settings.simulation_mode,
        )

        daily_usage = self._daily_usage_info(settings)
        eligible_count = int(validation["eligible_rows"])
        est_seconds = estimate_duration_seconds(
            eligible_count,
            settings.min_delay_seconds,
            settings.max_delay_seconds,
            settings.batch_size,
            settings.batch_pause_minutes,
        )

        blocking_errors: list[str] = []
        warnings: list[str] = []

        if validation["active_rows"] == 0:
            blocking_errors.append("No recipient rows added.")
        if validation["invalid_email_rows"] > 0:
            blocking_errors.append(f"{validation['invalid_email_rows']} row(s) have invalid email addresses.")
        if validation["empty_required_rows"] > 0:
            blocking_errors.append(f"{validation['empty_required_rows']} row(s) are missing Email or Subject.")
        if validation["duplicate_rows"] > 0:
            blocking_errors.append(
                f"{validation['unique_duplicate_addresses']} duplicate email address(es) found in grid."
            )
        if broken_greetings:
            blocking_errors.append(
                f"{len(broken_greetings)} row(s) would produce a broken greeting due to empty Name or Salutation."
            )
        if unresolved:
            blocking_errors.append(f"Unresolved placeholder(s): {', '.join(unresolved)}.")
        if body_empty:
            blocking_errors.append("Message body and greeting are empty.")
        if not attachments_info["all_exist"]:
            blocking_errors.append(
                f"{len(attachments_info['missing_paths'])} attachment file(s) cannot be found on disk."
            )
        if not sender_info.get("available"):
            blocking_errors.append(sender_info.get("message") or "Mail sender is unavailable.")
        if validation["active_rows"] > 0 and eligible_count == 0 and validation["suppressed_rows"] > 0:
            blocking_errors.append("All recipient rows are on the suppression list.")
        if not settings.simulation_mode and not draft.save_to_drafts and daily_usage["remaining"] <= 0:
            blocking_errors.append(
                f"Rolling 24-hour daily cap reached ({daily_usage['used_24h']} / {daily_usage['daily_cap']})."
            )

        if attachments_info["exceeds_warning"]:
            warnings.append(
                f"Total attachment size ({attachments_info['total_mb']} MB) exceeds {settings.attachment_warn_mb} MB."
            )
        if validation["suppressed_rows"] > 0:
            warnings.append(
                f"{validation['suppressed_rows']} row(s) are on the suppression list and will be skipped."
            )
        if prev_sent_matches:
            warnings.append(
                f"{len(prev_sent_matches)} recipient(s) already received the same subject in an earlier campaign."
            )
        if (
            not settings.simulation_mode
            and not draft.save_to_drafts
            and 0 < daily_usage["remaining"] < eligible_count
        ):
            warnings.append(
                f"Only {daily_usage['remaining']} sends remain in the 24-hour cap ({eligible_count} eligible rows)."
            )

        return {
            "ok": True,
            "can_start": len(blocking_errors) == 0,
            "blocking_errors": blocking_errors,
            "warnings": warnings,
            "validation": validation,
            "broken_greetings": broken_greetings,
            "unresolved_placeholders": unresolved,
            "attachments": attachments_info,
            "sender": sender_info,
            "previously_sent_matches": prev_sent_matches,
            "daily_usage": daily_usage,
            "eligible_count": eligible_count,
            "estimated_duration_seconds": est_seconds,
            "selected_account_id": draft.selected_account_id,
            "save_to_drafts": draft.save_to_drafts,
            "simulation_mode": settings.simulation_mode,
        }

    def send_test_email(self, payload: dict[str, Any]) -> dict[str, Any]:
        test_email = str(payload.get("test_email") or "").strip()
        if not is_valid_email(test_email):
            return {"ok": False, "message": "Enter a valid test recipient email address."}

        draft_payload = payload.get("draft")
        draft = self._build_draft_from_payload(draft_payload)
        draft.test_recipient_email = test_email
        self._storage.save_draft(draft)

        rows = normalize_rows(draft.rows)
        if not rows:
            return {"ok": False, "message": "Add at least one recipient row to use for test data."}

        row_index = max(0, min(len(rows) - 1, int(payload.get("row_index", 0))))
        row = rows[row_index]
        settings = self._storage.get_settings()

        att_info = inspect_attachments(draft.attachments, settings.attachment_warn_mb)
        if not att_info["all_exist"]:
            return {
                "ok": False,
                "message": f"Missing attachment file: {att_info['missing_paths'][0]}",
            }

        sender = self._get_sender(settings)
        avail = sender.check_availability()
        if not avail.available:
            return {"ok": False, "message": avail.message, "detail": avail.detail}

        rendered = render_email_for_recipient(
            row,
            draft.greeting_template,
            draft.body_html,
            append_opt_out=draft.append_opt_out,
            opt_out_text=settings.opt_out_text,
        )
        msg = MailMessage(
            to_email=test_email,
            subject=f"[TEST] {rendered.subject}" if rendered.subject else "[TEST] CutomMail Preview",
            html_body=rendered.html_body,
            plain_body=rendered.plain_body,
            attachments=draft.attachments,
            inline_images=rendered.inline_images,
            account_id=draft.selected_account_id,
            keep_signature=settings.keep_outlook_signature,
            save_to_drafts=draft.save_to_drafts,
            campaign_id=0,
            row_index=row_index,
        )

        sender.initialize_worker()
        try:
            outcome = sender.send_message(msg)
        finally:
            sender.uninitialize_worker()

        if not outcome.success:
            return {"ok": False, "message": outcome.error or "Test send failed."}

        logger.info("Sent test email for row %s (mode=%s)", row_index + 1, avail.mode)
        return {
            "ok": True,
            "status_label": outcome.status_label,
            "artifact_path": outcome.artifact_path,
            "message": (
                f"Test email written to {outcome.artifact_path}"
                if outcome.artifact_path
                else f"Test email {outcome.status_label.lower()} for {test_email}."
            ),
        }

    # ------------------------------------------------------------------
    # Campaign Execution (Start / Pause / Resume / Stop / Recovery)
    # ------------------------------------------------------------------

    def start_campaign(self, payload: dict[str, Any] | None = None) -> dict[str, Any]:
        if self._worker.is_running():
            return {"ok": False, "message": "A campaign is already running."}

        preflight = self.run_preflight(payload, allow_launch_outlook=True)
        if not preflight["can_start"]:
            return {
                "ok": False,
                "message": preflight["blocking_errors"][0],
                "preflight": preflight,
            }

        settings = self._storage.get_settings()
        draft = self._storage.get_draft()
        rows = [r for r in normalize_rows(draft.rows) if not r.is_completely_empty()]
        sender = self._get_sender(settings)
        sender_info = preflight["sender"]

        account_name = ""
        for acc in sender_info.get("accounts", []):
            if acc.get("id") == draft.selected_account_id:
                account_name = acc.get("email") or acc.get("display_name") or ""
                break
        if not account_name and sender_info.get("accounts"):
            first_acc = sender_info["accounts"][0]
            account_name = first_acc.get("email") or first_acc.get("display_name") or ""

        campaign_id = self._storage.create_campaign(
            rows=rows,
            greeting_template=draft.greeting_template,
            body_html=draft.body_html,
            attachments=draft.attachments,
            append_opt_out=draft.append_opt_out,
            opt_out_text=settings.opt_out_text,
            keep_signature=settings.keep_outlook_signature,
            mode=sender_info.get("mode", "simulator"),
            mode_label=sender_info.get("mode_label", "Simulation mode"),
            is_simulation=settings.simulation_mode,
            save_to_drafts=draft.save_to_drafts,
            account_id=draft.selected_account_id,
            account_name=account_name,
        )

        self._worker.start_campaign(campaign_id, sender, settings)
        logger.info("Started campaign %s with %s row(s)", campaign_id, len(rows))
        return {
            "ok": True,
            "campaign_id": campaign_id,
            "status": self._worker.get_status(campaign_id),
        }

    def pause_campaign(self) -> dict[str, Any]:
        ok = self._worker.pause()
        return {"ok": ok, "status": self._worker.get_status()}

    def resume_campaign(self) -> dict[str, Any]:
        ok = self._worker.resume()
        return {"ok": ok, "status": self._worker.get_status()}

    def stop_campaign(self) -> dict[str, Any]:
        ok = self._worker.stop()
        return {"ok": ok, "status": self._worker.get_status()}

    def get_campaign_status(self, campaign_id: int | None = None) -> dict[str, Any]:
        settings = self._storage.get_settings()
        return {
            "ok": True,
            "status": self._worker.get_status(campaign_id),
            "daily_usage": self._daily_usage_info(settings),
        }

    def resume_interrupted_campaign(self, campaign_id: int) -> dict[str, Any]:
        if self._worker.is_running():
            return {"ok": False, "message": "Another campaign is already running."}

        camp = self._storage.get_campaign(int(campaign_id))
        if not camp:
            return {"ok": False, "message": "Campaign not found."}

        pending = self._storage.get_campaign_rows(int(campaign_id), status_filter="pending")
        if not pending:
            self._storage.dismiss_interrupted_campaign(int(campaign_id))
            return {"ok": False, "message": "No pending rows remain in that campaign."}

        settings = self._storage.get_settings()
        if bool(camp["is_simulation"]) != bool(settings.simulation_mode):
            settings.simulation_mode = bool(camp["is_simulation"])

        sender = self._get_sender(settings)
        avail = sender.check_availability()
        if not avail.available:
            return {"ok": False, "message": avail.message}

        self._worker.start_campaign(int(campaign_id), sender, settings)
        logger.info("Resumed interrupted campaign %s (%s pending rows)", campaign_id, len(pending))
        return {
            "ok": True,
            "campaign_id": int(campaign_id),
            "status": self._worker.get_status(int(campaign_id)),
        }

    def dismiss_interrupted_campaign(self, campaign_id: int) -> dict[str, Any]:
        self._storage.dismiss_interrupted_campaign(int(campaign_id))
        return {"ok": True}

    # ------------------------------------------------------------------
    # History & Failed Row Retry
    # ------------------------------------------------------------------

    def list_campaigns(self) -> dict[str, Any]:
        return {
            "ok": True,
            "campaigns": self._storage.list_campaigns(limit=100),
            "daily_usage": self._daily_usage_info(),
        }

    def get_campaign_details(self, campaign_id: int) -> dict[str, Any]:
        camp = self._storage.get_campaign(int(campaign_id))
        if not camp:
            return {"ok": False, "message": "Campaign not found."}
        rows = self._storage.get_campaign_rows(int(campaign_id))
        return {"ok": True, "campaign": camp, "rows": rows}

    def export_campaign_history(self, campaign_id: int) -> dict[str, Any]:
        if self._window is None:
            return {"ok": False, "cancelled": False, "message": "Window handle is unavailable."}
        camp = self._storage.get_campaign(int(campaign_id))
        if not camp:
            return {"ok": False, "cancelled": False, "message": "Campaign not found."}
        rows = self._storage.get_campaign_rows(int(campaign_id))

        try:
            import webview

            dialog_type = webview.FileDialog.SAVE if hasattr(webview, "FileDialog") else webview.SAVE_DIALOG
            result = self._window.create_file_dialog(
                dialog_type,
                save_filename=f"cutommail_campaign_{campaign_id}.xlsx",
                file_types=("Excel Workbook (*.xlsx)",),
            )
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

        if not result:
            return {"ok": True, "cancelled": True}

        target = result[0] if isinstance(result, (list, tuple)) else result
        try:
            saved = export_campaign_history_xlsx(target, camp, rows)
            return {"ok": True, "cancelled": False, "path": str(saved)}
        except Exception as exc:
            return {"ok": False, "cancelled": False, "message": str(exc)}

    def load_failed_rows_for_retry(self, campaign_id: int) -> dict[str, Any]:
        camp = self._storage.get_campaign(int(campaign_id))
        if not camp:
            return {"ok": False, "message": "Campaign not found."}

        failed = self._storage.get_campaign_rows(int(campaign_id), status_filter="failed")
        if not failed:
            return {"ok": False, "message": "This campaign has no failed rows to retry."}

        retry_rows = [
            [r["email"], r["subject"], r["salutation"], r["name"]]
            for r in failed
        ]
        draft = CampaignDraft(
            rows=retry_rows,
            greeting_template=camp["greeting_template"],
            body_html=camp["body_html"],
            attachments=camp["attachments"],
            append_opt_out=bool(camp["append_opt_out"]),
            selected_account_id=camp["account_id"],
            save_to_drafts=bool(camp["save_to_drafts"]),
        )
        self._storage.save_draft(draft)
        return {
            "ok": True,
            "failed_count": len(retry_rows),
            "draft": draft.to_dict(),
        }

    # ------------------------------------------------------------------
    # Suppression List
    # ------------------------------------------------------------------

    def list_suppressed(self, query: str = "") -> dict[str, Any]:
        return {
            "ok": True,
            "items": self._storage.list_suppressed(query=query),
        }

    def add_suppressed(self, emails_text: str, reason: str = "Opted out") -> dict[str, Any]:
        raw_tokens = re.split(r"[\s,;]+", emails_text or "")
        valid: list[str] = []
        invalid: list[str] = []
        for token in raw_tokens:
            cleaned = token.strip()
            if not cleaned:
                continue
            if is_valid_email(cleaned):
                valid.append(cleaned)
            else:
                invalid.append(cleaned)

        if not valid and invalid:
            return {
                "ok": False,
                "message": f"Invalid email address: {invalid[0]}",
                "added": 0,
            }
        if not valid:
            return {"ok": False, "message": "Enter at least one email address.", "added": 0}

        added = self._storage.add_suppressed(valid, reason=reason or "Opted out")
        return {
            "ok": True,
            "added": added,
            "invalid": invalid,
            "items": self._storage.list_suppressed(),
        }

    def remove_suppressed(self, email: str) -> dict[str, Any]:
        removed = self._storage.remove_suppressed(email)
        return {
            "ok": removed,
            "items": self._storage.list_suppressed(),
        }
