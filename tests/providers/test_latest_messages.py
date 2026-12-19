import re
from datetime import UTC, datetime
from pathlib import Path
from types import SimpleNamespace

import pytest

from email_handler.providers import OutlookProvider


class Items(list):
    def Restrict(self, query):
        self.query = query
        return self

    def Sort(self, key, descending):
        assert key == "[ReceivedTime]"
        self.sort(key=lambda item: item.ReceivedTime, reverse=descending)


class FilteringItems(Items):
    """Simulate a store whose searchable subject can differ from item.Subject."""

    def Restrict(self, query):
        self.query = query
        subjects = {
            value.replace('""', '"')
            for value in re.findall(r'\[Subject\] = "((?:[^"]|"")*)"', query)
        }
        return Items(
            item
            for item in self
            if not subjects
            or getattr(item, "indexed_subject", item.Subject) in subjects
        )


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


@pytest.mark.parametrize("indexed_subject", ["Sales", "RE: Sales", "Fwd: RE: Sales"])
def test_exact_search_finds_forward_regardless_of_indexed_prefixes(indexed_subject):
    forward = mail(9, "Fwd: RE: Sales")
    forward.indexed_subject = indexed_subject
    items = FilteringItems([forward, mail(10, "Sales"), mail(9, "RE: Sales")])

    matches = provider(items).latest_messages(
        folder="Inbox", subjects=["Fwd: RE: Sales"]
    )

    assert [match.subject for match in matches] == ["Fwd: RE: Sales"]


@pytest.mark.parametrize(
    "declared, actual, expected",
    [
        ("Sales", "Sales", True),
        ("Sales", "RE: Sales", False),
        ("RE: Sales", "Sales", False),
        ("RE: Sales", "RE: Sales", True),
        ("RE: Sales", "Re: Sales", False),
        ("RE: Sales", "RE: RE: Sales", False),
        ("RE: Sales", "RE:Sales", False),
        ("RE: Sales", "RE:  Sales", False),
        ("FW: Sales", "Fwd: Sales", False),
        ("Fwd: Sales", "Fwd: Sales", True),
        ("FW: RE: Sales", "FW: RE: Sales", True),
        ("FW: RE: Sales", "RE: FW: Sales", False),
        ("FW: RE: Sales", "  FW: RE: Sales ", True),
    ],
)
def test_latest_checks_the_original_subject(declared, actual, expected):
    outlook = provider(Items([mail(9, actual)]))
    exact = outlook.latest_messages(folder="Inbox", subjects=[declared])
    assert [match.subject for match in exact] == ([actual] if expected else [])
    partial = outlook.latest_messages(
        folder="Inbox", subjects=["sales"], exact_match=False
    )
    assert [match.subject for match in partial] == [actual]


def test_partial_search_requires_the_whole_substring_including_prefix():
    items = Items([mail(11, "Sales"), mail(10, "FW: Sales"), mail(9, "RE: FWD: sales")])
    matches = provider(items).latest_messages(
        folder="Inbox", subjects=["Fwd: Sales"], exact_match=False
    )
    assert [match.subject for match in matches] == ["RE: FWD: sales"]


def test_exact_alternatives_share_escaped_candidates_and_date_bounds():
    subject = 'fw:Re:\tRE:Sales: "July"'
    items = FilteringItems([mail(9, subject), mail(10, 'Sales: "July"')])
    matches = provider(items).latest_messages(
        folder="Inbox",
        subjects=[subject, 'RE:Sales: "July"', "Fwd:"],
        date_from=datetime(2026, 11, 1, 9, tzinfo=UTC),
        date_to=datetime(2026, 11, 1, 10, tzinfo=UTC),
    )
    assert [match.subject for match in matches] == [subject]
    assert items.query.startswith(
        '([Subject] = "fw:Re:\tRE:Sales: ""July""" OR [Subject] = "Re:\tRE:Sales: ""July""" '
        'OR [Subject] = "RE:Sales: ""July""" OR [Subject] = "Sales: ""July""" '
        'OR [Subject] = "Fwd:") AND [ReceivedTime] >= '
    )
    assert " AND [ReceivedTime] < " in items.query


def test_only_valid_prefixed_alternatives_can_tie_at_an_inclusive_bound():
    items = Items(
        [
            mail(8, "RE: Sales"),
            mail(9, "Sales"),
            mail(9, "RE: Sales"),
            mail(9, "RE: Sales", "other"),
            mail(9, "Fwd: Sales"),
            mail(10, "RE: Sales"),
        ]
    )
    matches = provider(items).latest_messages(
        folder="Inbox",
        subjects=["RE: Sales", "Fwd: Sales"],
        sender="SENDER@example.com",
        date_from=datetime(2026, 11, 1, 9, tzinfo=UTC),
        date_to=datetime(2026, 11, 1, 9, tzinfo=UTC),
    )
    assert [match.subject for match in matches] == ["RE: Sales", "Fwd: Sales"]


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
