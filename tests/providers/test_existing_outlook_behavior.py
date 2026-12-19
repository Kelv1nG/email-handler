from datetime import UTC, datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock

import pytest

from email_handler.providers.outlook import OutlookProvider
from email_handler.schemas.filter import (
    AttachmentFilter,
    BodyFilter,
    DateFilter,
    FolderFilter,
    KeywordFilter,
    SearchQuery,
)
from email_handler.schemas.result import EmailRecord


def record(subject, body="", attachments=None):
    return EmailRecord(
        subject=subject,
        sender="Sender",
        sender_email="sender@example.com",
        received_time=datetime(2026, 9, 23, 10, 0),
        body=body,
        attachments=attachments or [],
    )


def test_filter_emails_keeps_existing_subject_filtering(monkeypatch):
    provider = object.__new__(OutlookProvider)
    quarterly = record("Quarterly Report")
    unrelated = record("Team Lunch")
    monkeypatch.setattr(
        provider,
        "_search_folder",
        lambda *_args: [quarterly, unrelated],
    )
    query = SearchQuery(
        name="reports",
        email_filters=[
            FolderFilter(folder_name="Inbox"),
            KeywordFilter(keywords=["quarterly"], exact_match=False),
        ],
    )

    assert provider.filter_emails([query])["reports"].records == [quarterly]


class FolderItems(list):
    def __init__(self, messages):
        super().__init__(messages)
        self.Restrict = Mock(return_value=self)
        self.Sort = Mock()


def grouped_provider(*subjects):
    items = FolderItems(
        SimpleNamespace(
            Class=43,
            Subject=subject,
            ReceivedTime=datetime(2026, 9, 23, 10, tzinfo=UTC),
            SenderName="Sender",
            SenderEmailAddress="sender@example.com",
            Body="",
            Attachments=FakeAttachments(),
        )
        for subject in subjects
    )
    provider = object.__new__(OutlookProvider)
    provider._message_cache = {}
    provider.namespace = SimpleNamespace(
        GetDefaultFolder=lambda _: SimpleNamespace(Items=items)
    )
    return provider, items


def test_grouped_exact_queries_share_candidates_but_keep_distinct_results():
    provider, items = grouped_provider(
        "Sales", "RE: Sales", "Fwd: RE: Sales", "Re: Sales"
    )
    # A candidate that matches neither literal must not require a body read.
    del items[0].Body
    queries = [
        SearchQuery(
            name=name,
            email_filters=[KeywordFilter(keywords=[subject], exact_match=True)],
        )
        for name, subject in [("forward", "Fwd: RE: Sales"), ("reply", "RE: Sales")]
    ]
    results = provider.filter_emails(queries)
    items.Restrict.assert_called_once_with(
        '([Subject] = "Fwd: RE: Sales" OR [Subject] = "RE: Sales" OR [Subject] = "Sales")'
    )
    assert [r.subject for r in results["forward"].records] == ["Fwd: RE: Sales"]
    assert [r.subject for r in results["reply"].records] == ["RE: Sales"]


@pytest.mark.parametrize("extra_queries", [("all",), ("partial",), ("all", "partial")])
def test_grouped_queries_only_restrict_by_date_for_broad_searches(extra_queries):
    provider, items = grouped_provider("RE: Sales", "sales report", "Lunch")
    bounds = DateFilter(date_from=datetime(2026, 9, 23, tzinfo=UTC))
    exact = KeywordFilter(keywords=["RE: Sales"], exact_match=True)
    queries = [SearchQuery(name="exact", email_filters=[bounds, exact])]
    if "all" in extra_queries:
        queries.append(SearchQuery(name="all", email_filters=[bounds]))
    if "partial" in extra_queries:
        partial = KeywordFilter(keywords=["sales"], exact_match=False)
        queries.append(SearchQuery(name="partial", email_filters=[bounds, partial]))
    results = provider.filter_emails(queries)
    restriction = items.Restrict.call_args.args[0]
    assert "[ReceivedTime]" in restriction and "[Subject]" not in restriction
    assert [r.subject for r in results["exact"].records] == ["RE: Sales"]
    if "all" in extra_queries:
        assert [r.subject for r in results["all"].records] == [
            "RE: Sales",
            "sales report",
            "Lunch",
        ]
    if "partial" in extra_queries:
        assert [r.subject for r in results["partial"].records] == [
            "RE: Sales",
            "sales report",
        ]


def test_unfiltered_query_does_not_inherit_any_restrictions():
    provider, items = grouped_provider("RE: Sales", "Lunch")
    queries = [
        SearchQuery(name="all", email_filters=[]),
        SearchQuery(
            name="exact",
            email_filters=[
                KeywordFilter(keywords=["RE: Sales"], exact_match=True),
                DateFilter(
                    date_from=datetime(2026, 10, 1, tzinfo=UTC),
                    date_to=datetime(2026, 11, 1, tzinfo=UTC),
                ),
            ],
        ),
    ]
    results = provider.filter_emails(queries)
    items.Restrict.assert_not_called()
    assert [r.subject for r in results["all"].records] == ["RE: Sales", "Lunch"]
    assert not results["exact"].records


def test_grouped_mail_access_errors_propagate():
    provider, items = grouped_provider("RE: Sales")
    del items[0].Class
    with pytest.raises(AttributeError):
        provider.filter_emails([SearchQuery(name="all", email_filters=[])])


def test_filter_body_keeps_plain_text_body_matching():
    provider = object.__new__(OutlookProvider)
    matching = record("First", body="Contains needle")
    other = record("Second", body="No match")

    result = provider.filter_body(
        [matching, other],
        BodyFilter(keywords=["needle"], exact_match=False),
    )

    assert result == {provider._make_email_key(matching): "Contains needle"}


class FakeAttachment:
    def __init__(self, filename, content):
        self.FileName = filename
        self.content = content

    def SaveAsFile(self, path):
        Path(path).write_bytes(self.content)


class FakeAttachments:
    def __init__(self, *attachments):
        self._attachments = attachments
        self.Count = len(attachments)

    def Item(self, one_based_index):
        return self._attachments[one_based_index - 1]


def test_filter_attachments_keeps_filename_filtering_and_binary_reads(tmp_path):
    item = record(
        "Report",
        attachments=["Monthly Report.CSV", "ignore.txt"],
    )
    message = type(
        "Message",
        (),
        {
            "Attachments": FakeAttachments(
                FakeAttachment("Monthly Report.CSV", b"csv-content"),
                FakeAttachment("ignore.txt", b"ignore"),
            )
        },
    )()
    provider = object.__new__(OutlookProvider)
    provider._message_cache = {provider._get_cache_key(item): message}
    provider._temp_dir = str(tmp_path)
    attachment_filter = AttachmentFilter(
        filters=[KeywordFilter(keywords=["report"], exact_match=False)]
    )

    assert provider.filter_attachments([item], attachment_filter) == {
        "Monthly Report.CSV": b"csv-content"
    }
