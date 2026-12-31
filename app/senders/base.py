"""Abstract MailSender interface and shared messaging data structures."""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import asdict, dataclass, field
from typing import Any

from app.merge import InlineImage


@dataclass(slots=True)
class AccountInfo:
    """Selectable sending account exposed by a MailSender."""

    id: str
    display_name: str
    email: str = ""
    kind: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class SenderAvailability:
    """Result of checking whether a MailSender backend is ready."""

    available: bool
    mode: str
    mode_label: str
    message: str
    detail: str = ""
    accounts: list[AccountInfo] = field(default_factory=list)
    supports_drafts: bool = True
    supports_accounts: bool = True

    def to_dict(self) -> dict[str, Any]:
        return {
            "available": self.available,
            "mode": self.mode,
            "mode_label": self.mode_label,
            "message": self.message,
            "detail": self.detail,
            "accounts": [a.to_dict() for a in self.accounts],
            "supports_drafts": self.supports_drafts,
            "supports_accounts": self.supports_accounts,
        }


@dataclass(slots=True)
class MailMessage:
    """Single individual recipient email message handed to a MailSender."""

    to_email: str
    subject: str
    html_body: str
    plain_body: str = ""
    attachments: list[str] = field(default_factory=list)
    inline_images: list[InlineImage] = field(default_factory=list)
    account_id: str = ""
    keep_signature: bool = True
    save_to_drafts: bool = False
    campaign_id: int = 0
    row_index: int = 0


@dataclass(slots=True)
class SendOutcome:
    """Result of handing one MailMessage to a MailSender."""

    success: bool
    status_label: str
    error: str = ""
    security_blocked: bool = False
    artifact_path: str = ""


class MailSender(ABC):
    """Unified interface for Simulation, Windows Outlook Classic, and macOS Legacy Outlook."""

    @abstractmethod
    def check_availability(self) -> SenderAvailability:
        """Check whether this sender can operate and list available accounts."""

    def initialize_worker(self) -> None:
        """Initialize per-thread resources (e.g., COM apartment on Windows)."""

    def uninitialize_worker(self) -> None:
        """Clean up per-thread resources."""

    @abstractmethod
    def send_message(self, msg: MailMessage) -> SendOutcome:
        """Deliver or draft a single recipient message."""
