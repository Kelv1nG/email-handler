"""Capture one email in a private, empty staging directory.

Use ordinal filenames so untrusted attachment names never become filesystem paths.
The caller owns the staging directory and must discard it after a failed capture.
"""

from collections import Counter
from email.utils import parseaddr
from pathlib import Path

import extract_msg
from extract_msg.enums import DeencapType


def _person(name, address):
    return {"name": (name or "").strip(), "email": (address or "").strip()}


def _capture(
    directory, requested, *, subject, sender, sent, recipients, html, files, save
):
    directory = Path(directory)
    names = [name for name, _ in files]
    if html:
        with (directory / "body.html").open("xb") as stream:
            stream.write(html)
    wanted = {name.casefold() for name in requested}
    counts = Counter(name.casefold() for name in names)
    errors = []
    for index, (name, attachment) in enumerate(files):
        key = name.casefold()
        if key not in wanted or counts[key] != 1:
            continue
        target = directory / f"attachment-{index}"
        if target.exists() or target.is_symlink():
            raise FileExistsError(target)
        try:
            save(attachment, target)
        except Exception:
            # A broken attachment must not prevent capturing independent siblings.
            target.unlink(missing_ok=True)
            errors.append(name)
    return {
        "metadata": {
            "subject": subject or "",
            "sender": sender,
            "sent_at": sent.isoformat() if sent else None,
            "to": recipients,
            "attachments": names,
        },
        "errors": errors,
    }


def _recipient(person):
    entry = person.AddressEntry
    address = person.Address
    if entry and entry.Type == "EX":
        exchange = entry.GetExchangeUser() or entry.GetExchangeDistributionList()
        address = exchange.PrimarySmtpAddress if exchange else ""
    return _person(person.Name, address)


def capture_outlook_item(item, directory, requested, sender_email):
    return _capture(
        directory,
        requested,
        subject=item.Subject,
        sender=_person(item.SenderName, sender_email),
        sent=item.SentOn,
        recipients=[
            _recipient(person) for person in item.Recipients if person.Type == 1
        ],
        html=(item.HTMLBody or "").encode("utf-8"),
        files=[(attachment.FileName, attachment) for attachment in item.Attachments],
        save=lambda attachment, path: attachment.SaveAsFile(str(path)),
    )


def _save_bytes(attachment, target):
    data = attachment.data
    if not isinstance(data, bytes):
        raise ValueError("Expected a file attachment")
    with target.open("xb") as stream:
        stream.write(data)


def _original_html(message):
    html = message.getStream("__substg1.0_10130102")
    if not html and message.rtfBody:
        html = message.deencapsulateBody(message.rtfBody, DeencapType.HTML)
    return html.encode("utf-8") if isinstance(html, str) else html


def capture_msg(path: str | Path, directory: str | Path, requested: list[str]) -> dict:
    """Read a local or network MSG with extract-msg, without starting Outlook."""
    try:
        message = extract_msg.openMsg(str(path))
        try:
            name, address = parseaddr(message.sender or "")
            sender = _person(
                message.getStringStream("__substg1.0_0C1A") or name,
                message.getStringStream("__substg1.0_5D01") or address,
            )
            return _capture(
                directory,
                requested,
                subject=message.subject,
                sender=sender,
                sent=message.date,
                recipients=[
                    _person(person.name, person.smtpAddress or person.email)
                    for person in message.recipients
                    if person.type.value == 1
                ],
                # htmlBody synthesizes HTML from plain text when no HTML exists.
                html=_original_html(message),
                files=[
                    (item.longFilename or item.shortFilename or "", item)
                    for item in message.attachments
                ],
                save=_save_bytes,
            )
        finally:
            message.close()
    except OSError:
        raise
    except Exception as error:
        raise ValueError("Invalid or unsupported manual MSG file") from error
