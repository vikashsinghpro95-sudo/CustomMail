"""Core domain models and validation helpers for CutomMail."""

from __future__ import annotations

import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from app.paths import get_default_simulations_dir

VALID_SCREENS: tuple[str, ...] = (
    "recipients",
    "compose",
    "review",
    "send",
    "history",
    "settings",
)

VALID_THEMES: tuple[str, ...] = ("system", "light", "dark")

MIN_ALLOWED_DELAY_SECONDS = 3

ALLOWED_PLACEHOLDERS: tuple[str, ...] = ("Salutation", "Name", "Email", "Subject")

DEFAULT_GREETING = "{{Salutation}} {{Name}},"
DEFAULT_OPT_OUT_TEXT = (
    "If you no longer wish to receive these emails, please reply with \"Unsubscribe\"."
)


def is_simulation_forced(platform_name: str | None = None) -> bool:
    """Return True when real Outlook sending is unavailable on this OS."""
    target_platform = platform_name or sys.platform
    return target_platform not in {"win32", "darwin"}


def _parse_int(value: Any, field_name: str, errors: dict[str, str], default: int) -> int:
    if isinstance(value, bool):
        errors[field_name] = "Enter a valid whole number."
        return default
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        if value.is_integer():
            return int(value)
        errors[field_name] = "Enter a whole number."
        return default
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            errors[field_name] = "This field is required."
            return default
        try:
            return int(stripped)
        except ValueError:
            errors[field_name] = "Enter a valid whole number."
            return default
    errors[field_name] = "Enter a valid whole number."
    return default


def _parse_float(value: Any, field_name: str, errors: dict[str, str], default: float) -> float:
    if isinstance(value, bool):
        errors[field_name] = "Enter a valid number."
        return default
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return default
        try:
            return float(stripped)
        except ValueError:
            errors[field_name] = "Enter a valid number."
            return default
    errors[field_name] = "Enter a valid number."
    return default


def _parse_bool(value: Any, default: bool) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    if isinstance(value, str):
        lowered = value.strip().lower()
        if lowered in {"1", "true", "yes", "on"}:
            return True
        if lowered in {"0", "false", "no", "off"}:
            return False
    return default


@dataclass(slots=True)
class AppSettings:
    """Persisted user configuration for CutomMail."""

    theme: str = "system"
    simulation_mode: bool = False
    simulation_output_dir: str = ""
    simulator_failure_rate: float = 0.0
    min_delay_seconds: int = 20
    max_delay_seconds: int = 45
    batch_size: int = 50
    batch_pause_minutes: int = 10
    daily_cap: int = 300
    attachment_warn_mb: int = 20
    append_opt_out: bool = True
    opt_out_text: str = DEFAULT_OPT_OUT_TEXT
    keep_outlook_signature: bool = True

    @classmethod
    def defaults(cls, platform_name: str | None = None) -> AppSettings:
        """Create default settings appropriate for the host platform."""
        forced_sim = is_simulation_forced(platform_name)
        return cls(
            theme="system",
            simulation_mode=True if forced_sim else False,
            simulation_output_dir=str(get_default_simulations_dir()),
            simulator_failure_rate=0.0,
            min_delay_seconds=20,
            max_delay_seconds=45,
            batch_size=50,
            batch_pause_minutes=10,
            daily_cap=300,
            attachment_warn_mb=20,
            append_opt_out=True,
            opt_out_text=DEFAULT_OPT_OUT_TEXT,
            keep_outlook_signature=True,
        )

    @classmethod
    def from_payload(
        cls,
        payload: dict[str, Any],
        current: AppSettings | None = None,
        platform_name: str | None = None,
    ) -> tuple[AppSettings, dict[str, str]]:
        """Build and validate AppSettings from an arbitrary JS/DB dictionary."""
        base = current or cls.defaults(platform_name)
        errors: dict[str, str] = {}

        theme = str(payload.get("theme", base.theme)).strip().lower()
        if theme not in VALID_THEMES:
            errors["theme"] = "Choose System, Light, or Dark."
            theme = base.theme

        forced_sim = is_simulation_forced(platform_name)
        sim_mode = (
            True
            if forced_sim
            else _parse_bool(payload.get("simulation_mode", base.simulation_mode), base.simulation_mode)
        )

        raw_dir = str(payload.get("simulation_output_dir", base.simulation_output_dir)).strip()
        if not raw_dir:
            raw_dir = str(get_default_simulations_dir())

        sim_fail_rate = _parse_float(
            payload.get("simulator_failure_rate", base.simulator_failure_rate),
            "simulator_failure_rate",
            errors,
            base.simulator_failure_rate,
        )

        min_delay = _parse_int(
            payload.get("min_delay_seconds", base.min_delay_seconds),
            "min_delay_seconds",
            errors,
            base.min_delay_seconds,
        )
        max_delay = _parse_int(
            payload.get("max_delay_seconds", base.max_delay_seconds),
            "max_delay_seconds",
            errors,
            base.max_delay_seconds,
        )
        batch_size = _parse_int(
            payload.get("batch_size", base.batch_size),
            "batch_size",
            errors,
            base.batch_size,
        )
        batch_pause = _parse_int(
            payload.get("batch_pause_minutes", base.batch_pause_minutes),
            "batch_pause_minutes",
            errors,
            base.batch_pause_minutes,
        )
        daily_cap = _parse_int(
            payload.get("daily_cap", base.daily_cap),
            "daily_cap",
            errors,
            base.daily_cap,
        )
        attachment_warn_mb = _parse_int(
            payload.get("attachment_warn_mb", base.attachment_warn_mb),
            "attachment_warn_mb",
            errors,
            base.attachment_warn_mb,
        )

        opt_out_text = str(payload.get("opt_out_text", base.opt_out_text)).strip()
        if not opt_out_text:
            opt_out_text = DEFAULT_OPT_OUT_TEXT

        candidate = cls(
            theme=theme,
            simulation_mode=sim_mode,
            simulation_output_dir=raw_dir,
            simulator_failure_rate=sim_fail_rate,
            min_delay_seconds=min_delay,
            max_delay_seconds=max_delay,
            batch_size=batch_size,
            batch_pause_minutes=batch_pause,
            daily_cap=daily_cap,
            attachment_warn_mb=attachment_warn_mb,
            append_opt_out=_parse_bool(
                payload.get("append_opt_out", base.append_opt_out),
                base.append_opt_out,
            ),
            opt_out_text=opt_out_text,
            keep_outlook_signature=_parse_bool(
                payload.get("keep_outlook_signature", base.keep_outlook_signature),
                base.keep_outlook_signature,
            ),
        )
        errors.update(candidate.validate(existing_errors=errors))
        return candidate, errors

    def validate(self, existing_errors: dict[str, str] | None = None) -> dict[str, str]:
        """Validate domain invariants and return field-keyed error messages."""
        errors: dict[str, str] = dict(existing_errors or {})

        if self.theme not in VALID_THEMES:
            errors.setdefault("theme", "Choose System, Light, or Dark.")

        if "simulator_failure_rate" not in errors and (
            self.simulator_failure_rate < 0.0 or self.simulator_failure_rate > 100.0
        ):
            errors["simulator_failure_rate"] = "Failure rate must be between 0 and 100%."

        if "min_delay_seconds" not in errors and self.min_delay_seconds < MIN_ALLOWED_DELAY_SECONDS:
            errors["min_delay_seconds"] = (
                f"Minimum delay cannot be under {MIN_ALLOWED_DELAY_SECONDS} seconds."
            )

        if "max_delay_seconds" not in errors:
            if self.max_delay_seconds < MIN_ALLOWED_DELAY_SECONDS:
                errors["max_delay_seconds"] = (
                    f"Maximum delay cannot be under {MIN_ALLOWED_DELAY_SECONDS} seconds."
                )
            elif (
                "min_delay_seconds" not in errors
                and self.max_delay_seconds < self.min_delay_seconds
            ):
                errors["max_delay_seconds"] = (
                    "Maximum delay must be at least the minimum delay."
                )

        if "batch_size" not in errors and (self.batch_size < 1 or self.batch_size > 10000):
            errors["batch_size"] = "Batch size must be between 1 and 10,000."

        if "batch_pause_minutes" not in errors and (
            self.batch_pause_minutes < 0 or self.batch_pause_minutes > 1440
        ):
            errors["batch_pause_minutes"] = "Batch pause must be between 0 and 1,440 minutes."

        if "daily_cap" not in errors and (self.daily_cap < 1 or self.daily_cap > 10000):
            errors["daily_cap"] = "Daily cap must be between 1 and 10,000."

        if "attachment_warn_mb" not in errors and (
            self.attachment_warn_mb < 1 or self.attachment_warn_mb > 500
        ):
            errors["attachment_warn_mb"] = "Attachment warning must be between 1 and 500 MB."

        if not self.simulation_output_dir.strip():
            errors["simulation_output_dir"] = "Choose a folder for simulated .eml output."
        else:
            try:
                Path(self.simulation_output_dir).expanduser()
            except (OSError, ValueError):
                errors["simulation_output_dir"] = "Enter a valid folder path."

        return errors

    def to_dict(self) -> dict[str, Any]:
        """Serialize settings to a plain JSON-friendly dictionary."""
        return asdict(self)


@dataclass(slots=True)
class RecipientRow:
    """Single recipient row from the 4-column grid."""

    row_index: int
    email: str = ""
    subject: str = ""
    salutation: str = ""
    name: str = ""

    @classmethod
    def from_raw(cls, row_index: int, raw: Any) -> RecipientRow:
        """Normalize a dict or 4-element list/tuple into trimmed text fields."""
        if isinstance(raw, dict):
            email = str(raw.get("email") or "").strip()
            subject = str(raw.get("subject") or "").strip()
            salutation = str(raw.get("salutation") or "").strip()
            name = str(raw.get("name") or "").strip()
        elif isinstance(raw, (list, tuple)):
            padded = [str(raw[i]).strip() if i < len(raw) and raw[i] is not None else "" for i in range(4)]
            email, subject, salutation, name = padded
        else:
            email = subject = salutation = name = ""
        return cls(
            row_index=row_index,
            email=email,
            subject=subject,
            salutation=salutation,
            name=name,
        )

    def is_completely_empty(self) -> bool:
        return not (self.email or self.subject or self.salutation or self.name)

    def to_list(self) -> list[str]:
        return [self.email, self.subject, self.salutation, self.name]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class AttachmentItem:
    """Metadata for a file attached to every campaign email."""

    path: str
    name: str
    size_bytes: int
    exists: bool = True

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class CampaignDraft:
    """Current working campaign draft persisted across sessions."""

    rows: list[list[str]] = field(default_factory=list)
    greeting_template: str = DEFAULT_GREETING
    body_html: str = ""
    attachments: list[str] = field(default_factory=list)
    append_opt_out: bool = True
    selected_account_id: str = ""
    save_to_drafts: bool = False
    test_recipient_email: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any], default_opt_out: bool = True) -> CampaignDraft:
        raw_rows = data.get("rows") or []
        norm_rows: list[list[str]] = []
        for idx, item in enumerate(raw_rows):
            row = RecipientRow.from_raw(idx, item)
            norm_rows.append(row.to_list())
        # Trim trailing completely empty rows when persisting
        while norm_rows and not any(norm_rows[-1]):
            norm_rows.pop()

        attachments = [str(p).strip() for p in (data.get("attachments") or []) if str(p).strip()]
        return cls(
            rows=norm_rows,
            greeting_template=str(data.get("greeting_template", DEFAULT_GREETING)),
            body_html=str(data.get("body_html", "")),
            attachments=attachments,
            append_opt_out=_parse_bool(data.get("append_opt_out", default_opt_out), default_opt_out),
            selected_account_id=str(data.get("selected_account_id", "")),
            save_to_drafts=_parse_bool(data.get("save_to_drafts", False), False),
            test_recipient_email=str(data.get("test_recipient_email", "")).strip(),
        )
