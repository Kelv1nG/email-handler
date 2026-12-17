from datetime import datetime
from types import SimpleNamespace
from pathlib import Path

import pytest

from email_handler.providers import OutlookProvider


class Items(list):
    def Restrict(self, query):
        self.query = query
        return self

    def Sort(self, key, descending):
        assert key == "[ReceivedTime]"
        self.sort(key=lambda item: item.ReceivedTime, reverse=descending)


def mail(hour, subject, sender="sender@example.com"):
    # Intentionally no Body or Attachments. Search must never fetch them.
    return SimpleNamespace(
        Class=43,
        ReceivedTime=datetime(2026, 11, 1, hour),
        Subject=subject,
        SenderEmailAddress=sender,
        SenderEmailType="SMTP",
        EntryID=str(hour),
    )


def provider(items):
    result = object.__new__(OutlookProvider)
    folder = SimpleNamespace(Items=items, StoreID="store")
    result.namespace = SimpleNamespace(GetDefaultFolder=lambda _: folder)
    return result


def test_latest_applies_dates_to_all_subjects_and_skips_older_mail():
    items = Items(
        [mail(9, "Sales"), mail(10, 'Sales "final"'), mail(11, "Sales", "other")]
    )
    items[0].__dict__.pop("Subject")
    result = provider(items).latest_messages(
        folder="Inbox",
        subjects=["Sales", 'Sales "final"'],
        sender="Sender@example.com",
        date_from=datetime(2026, 11, 1),
        date_to=datetime(2026, 11, 1, 23, 59, 59),
    )
    assert len(result) == 1
    assert result[0].entry_id == "10" and result[0].store_id == "store"
    assert items.query.startswith(
        '([Subject] = "Sales" OR [Subject] = "Sales ""final""") AND '
    )
    assert "[ReceivedTime] >=" in items.query and "[ReceivedTime] <" in items.query


def test_partial_search_returns_ties_and_respects_inclusive_bounds():
    items = Items([mail(12, "Re: sales"), mail(9, "Sales May"), mail(9, "Final SALES")])
    result = provider(items).latest_messages(
        folder="Inbox",
        subjects=["sales"],
        exact_match=False,
        date_to=datetime(2026, 11, 1, 10),
    )
    assert "[Subject]" not in items.query
    assert [r.received_time.hour for r in result] == [9, 9]
    assert [r.subject for r in result] == ["Sales May", "Final SALES"]


def test_exact_search_rechecks_case_and_never_treats_read_errors_as_misses():
    items = Items([mail(12, "sales")])
    assert provider(items).latest_messages(folder="Inbox", subjects=["Sales"]) == []
    del items[0].Class
    with pytest.raises(AttributeError):
        provider(items).latest_messages(folder="Inbox", subjects=["Sales"])


def test_save_selected_message_by_id(tmp_path):
    result = provider(Items([mail(9, "Sales")]))
    reference = result.latest_messages(folder="Inbox", subjects=["Sales"])[0]
    result.namespace.GetItemFromID = lambda entry, store: SimpleNamespace(
        SaveAs=lambda path, kind: Path(path).write_text(f"{entry}/{store}/{kind}")
    )
    saved = result.save_message_by_id(reference, tmp_path / "report.msg")
    assert saved.read_text() == "9/store/9"


def test_archived_attachment_requires_unique_match(tmp_path):
    outlook = provider(Items())
    file = SimpleNamespace(
        FileName="Sales.XLSX",
        SaveAsFile=lambda path: Path(path).write_bytes(b"workbook"),
    )
    message = SimpleNamespace(Attachments=[file, file])
    outlook.namespace.OpenSharedItem = lambda path: message
    output = tmp_path / "data.xlsx"
    assert outlook.extract_saved_attachment("test.msg", "sales.xlsx", output) == 2
    assert not output.exists()
    message.Attachments.pop()
    assert outlook.extract_saved_attachment("test.msg", "sales.xlsx", output) == 1
    assert output.read_bytes() == b"workbook"
