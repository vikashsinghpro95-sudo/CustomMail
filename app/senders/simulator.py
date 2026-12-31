"""Cross-platform SimulatorSender writing standards-compliant .eml files."""

from __future__ import annotations

import mimetypes
import random
import re
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from pathlib import Path

from app.senders.base import AccountInfo, MailMessage, MailSender, SendOutcome, SenderAvailability


def _safe_filename(text: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", text.strip())
    return cleaned.strip("._") or "recipient"


class SimulatorSender(MailSender):
    """Writes one .eml file per recipient with HTML, CID inline images, and attachments."""

    def __init__(
        self,
        output_dir: Path | str,
        *,
        failure_rate_percent: float = 0.0,
        rng: random.Random | None = None,
    ) -> None:
        self.output_dir = Path(output_dir).expanduser().resolve()
        self.failure_rate_percent = max(0.0, min(100.0, float(failure_rate_percent)))
        self._rng = rng or random.Random()
        self._run_dir: Path | None = None

    def check_availability(self) -> SenderAvailability:
        try:
            self.output_dir.mkdir(parents=True, exist_ok=True)
            writable = self.output_dir.is_dir()
            msg = f"Writing .eml files to {self.output_dir}"
        except OSError as exc:
            writable = False
            msg = f"Simulation output folder is not writable: {exc}"

        return SenderAvailability(
            available=writable,
            mode="simulator",
            mode_label="Simulation mode",
            message=msg,
            detail="Nothing is sent over email; inspect generated .eml files in your chosen folder.",
            accounts=[AccountInfo(id="simulator", display_name="Simulation (.eml)", email="simulator@local")],
            supports_drafts=True,
            supports_accounts=False,
        )

    def send_message(self, msg: MailMessage) -> SendOutcome:
        if self.failure_rate_percent > 0.0:
            if self._rng.uniform(0.0, 100.0) < self.failure_rate_percent:
                return SendOutcome(
                    success=False,
                    status_label="Failed",
                    error="Simulated delivery failure (configured test failure rate).",
                )

        # Ensure output folder exists
        target_dir = self.output_dir / f"campaign_{msg.campaign_id or 'test'}"
        if msg.save_to_drafts:
            target_dir = target_dir / "drafts"
        target_dir.mkdir(parents=True, exist_ok=True)

        eml = EmailMessage()
        eml["From"] = msg.account_id or "sender@simulation.local"
        eml["To"] = msg.to_email
        eml["Subject"] = msg.subject
        eml["Date"] = formatdate(localtime=True)
        eml["Message-ID"] = make_msgid(domain="cutommail.local")
        eml["X-CutomMail-Mode"] = "Draft" if msg.save_to_drafts else "Simulation"

        plain_text = msg.plain_body or "HTML email"
        eml.set_content(plain_text, charset="utf-8")
        eml.add_alternative(msg.html_body, subtype="html", charset="utf-8")

        html_part = eml.get_payload()[1]
        for img in msg.inline_images:
            maintype, _, subtype = img.mime_type.partition("/")
            if not subtype:
                maintype, subtype = "image", "png"
            html_part.add_related(
                img.data,
                maintype=maintype,
                subtype=subtype,
                cid=f"<{img.cid}>",
                filename=img.filename,
                disposition="inline",
            )

        for raw_path in msg.attachments:
            path = Path(raw_path).expanduser().resolve()
            if not path.is_file():
                return SendOutcome(
                    success=False,
                    status_label="Failed",
                    error=f"Missing attachment: {path}",
                )
            ctype, encoding = mimetypes.guess_type(str(path))
            if ctype is None or encoding is not None:
                ctype = "application/octet-stream"
            maintype, subtype = ctype.split("/", 1)
            eml.add_attachment(
                path.read_bytes(),
                maintype=maintype,
                subtype=subtype,
                filename=path.name,
            )

        prefix = f"{msg.row_index + 1:04d}"
        file_name = f"{prefix}_{_safe_filename(msg.to_email)}.eml"
        out_path = target_dir / file_name
        # Avoid accidental overwrite when testing same row repeatedly
        counter = 1
        while out_path.exists():
            out_path = target_dir / f"{prefix}_{_safe_filename(msg.to_email)}_{counter}.eml"
            counter += 1

        out_path.write_bytes(eml.as_bytes())
        status_label = "Saved to Drafts" if msg.save_to_drafts else "Handed to Outlook"
        return SendOutcome(
            success=True,
            status_label=status_label,
            artifact_path=str(out_path),
        )
