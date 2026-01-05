import smtplib, ssl
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication
from typing import Optional, Sequence
from .settings import settings

def _ensure_iter(x: Optional[Sequence[str]]) -> list[str]:
    if not x:
        return []
    return [v for v in (x if isinstance(x, (list, tuple)) else [x]) if v]

def send_email(
    to_email: str | Sequence[str],
    subject: str,
    body_text: str,
    body_html: Optional[str] = None,
    attachments: Optional[Sequence[str]] = None,
    cc: Optional[Sequence[str]] = None,
    bcc: Optional[Sequence[str]] = None,
    reply_to: Optional[str] = None,
) -> None:
    to_list = _ensure_iter(to_email)
    cc_list = _ensure_iter(cc)
    bcc_list = _ensure_iter(bcc)
    all_rcpts = to_list + cc_list + bcc_list
    if not all_rcpts:
        raise ValueError("No recipients")

    msg = MIMEMultipart("alternative") if body_html else MIMEMultipart()
    msg["From"] = f"{settings.SENDER_NAME} <{settings.SMTP_EMAIL}>"
    msg["To"] = ", ".join(to_list)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    if reply_to:
        msg["Reply-To"] = reply_to
    msg["Subject"] = subject

    msg.attach(MIMEText(body_text, "plain", "utf-8"))
    if body_html:
        msg.attach(MIMEText(body_html, "html", "utf-8"))

    for path in _ensure_iter(attachments):
        with open(path, "rb") as f:
            filename = path.split("\\")[-1].split("/")[-1]
            part = MIMEApplication(f.read(), Name=filename)
        part["Content-Disposition"] = f'attachment; filename="{filename}"'
        msg.attach(part)

    ctx = ssl.create_default_context()
    with smtplib.SMTP_SSL(settings.SMTP_HOST, settings.SMTP_PORT, context=ctx, timeout=30) as server:
        server.login(settings.SMTP_EMAIL, settings.SMTP_APP_PASSWORD)
        server.sendmail(settings.SMTP_EMAIL, all_rcpts, msg.as_string())

def send_plain_email(to_email: str, subject: str, body_plain: str, attach_path: Optional[str] = None):
    send_email(
        to_email=to_email,
        subject=subject,
        body_text=body_plain,
        attachments=[attach_path] if attach_path else None,
    )
