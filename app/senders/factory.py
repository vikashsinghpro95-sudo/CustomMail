"""Factory returning the appropriate MailSender for settings and host OS."""

from __future__ import annotations

import sys

from app.models import AppSettings
from app.senders.base import MailSender
from app.senders.outlook_mac import OutlookMacSender
from app.senders.outlook_windows import OutlookWindowsSender
from app.senders.simulator import SimulatorSender


def create_mail_sender(settings: AppSettings, platform_name: str | None = None) -> MailSender:
    """Instantiate SimulatorSender, OutlookWindowsSender, or OutlookMacSender."""
    target = platform_name or sys.platform
    if settings.simulation_mode or target not in {"win32", "darwin"}:
        return SimulatorSender(
            output_dir=settings.simulation_output_dir,
            failure_rate_percent=settings.simulator_failure_rate,
        )
    if target == "win32":
        return OutlookWindowsSender()
    return OutlookMacSender()
