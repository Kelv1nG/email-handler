from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from email_handler.providers.outlook import MessageReference, OutlookProvider


def test_capture_reads_one_item_and_writes_only_requested_unique_files(tmp_path):
    provider = object.__new__(OutlookProvider)
    ref = MessageReference("id", "store", datetime(2026, 7, 1), "Fwd: RE: Sales")
    provider.namespace = Mock()
    files = [
        Mock(FileName=name)
        for name in ["Sales.xlsx", "extra.pdf", "a.pdf", "A.pdf", "bad.pdf"]
    ]
    files[0].SaveAsFile.side_effect = lambda path: Path(path).write_bytes(b"sales")
    files[4].SaveAsFile.side_effect = PermissionError("private")
    item = SimpleNamespace(
        Subject="Fwd: RE: Sales",
        SentOn=ref.received_time,
        SenderName="Finance",
        SenderEmailType="SMTP",
        SenderEmailAddress="finance@example.com",
        HTMLBody="<table><tr><td>July</td></tr></table>",
        Recipients=[
            SimpleNamespace(
                Type=1,
                Name="Team",
                Address="team@example.com",
                AddressEntry=SimpleNamespace(Type="SMTP"),
            ),
            SimpleNamespace(Type=2),
        ],
        Attachments=files,
    )
    provider.namespace.GetItemFromID.return_value = item
    result = provider.capture_message_by_id(
        ref, tmp_path, ["sales.xlsx", "a.pdf", "bad.pdf", "missing.pdf"]
    )
    provider.namespace.GetItemFromID.assert_called_once_with("id", "store")
    assert result["metadata"] == {
        "subject": "Fwd: RE: Sales",
        "sender": {"name": "Finance", "email": "finance@example.com"},
        "sent_at": "2026-07-01T00:00:00",
        "to": [{"name": "Team", "email": "team@example.com"}],
        "attachments": [a.FileName for a in files],
    }
    assert (tmp_path / "body.html").read_text() == item.HTMLBody
    assert (tmp_path / "attachment-0").read_bytes() == b"sales"
    assert result["errors"] == ["bad.pdf"]
    for skipped in files[1:4]:
        skipped.SaveAsFile.assert_not_called()


def test_manual_msg_preserves_real_html_without_outlook(tmp_path):
    from email_handler.capture import capture_msg

    source = Path(__file__).parents[1] / "fixtures/table_message.msg"
    result = capture_msg(source, tmp_path, [])
    assert result["metadata"]["subject"] == "Synthetic table fixture"
    assert b"<table" in (tmp_path / "body.html").read_bytes()
    invalid = tmp_path / "broken.msg"
    invalid.write_bytes(b"not a message")
    with pytest.raises(ValueError, match="MSG"):
        capture_msg(invalid, tmp_path, [])


def test_manual_msg_copies_only_requested_bytes(tmp_path, monkeypatch):
    from email_handler.capture import capture_msg
    import extract_msg

    msg = Mock(
        subject="Hello",
        sender="Sender <me@example.com>",
        date=None,
        recipients=[],
        attachments=[
            SimpleNamespace(longFilename="report.pdf", data=b"pdf"),
            SimpleNamespace(longFilename="extra.pdf"),
        ],
    )
    msg.rtfBody = None
    msg.getStream.return_value = None
    msg.getStringStream.return_value = None
    monkeypatch.setattr(extract_msg, "openMsg", lambda path: msg)
    result = capture_msg(tmp_path / "input.msg", tmp_path, ["report.pdf"])
    msg.close.assert_called_once()
    assert result["metadata"]["sender"] == {"name": "Sender", "email": "me@example.com"}
    assert (tmp_path / "attachment-0").read_bytes() == b"pdf"
    assert not (tmp_path / "body.html").exists()
