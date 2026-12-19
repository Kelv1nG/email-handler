# Email Extractor

A Python 3.12+ library for filtering Outlook email, extracting attachments and
plain-text bodies, and extracting structured HTML tables from live mail or
saved MSG files.

## Why tables use HTML

`EmailRecord.body` remains Outlook's plain-text `Body` for backward compatibility.
Tables use `HTMLBody` because plain text no longer contains `th`, `tr`, or `td`
structure.

## Install

    uv sync --group dev

To use this repository from another project, install its distribution
(`email-extractor`) from a wheel or local checkout, for example:

    python -m pip install /path/to/email-handler

Python imports use the `email_handler` package:

```python
from email_handler.schemas import TableSelector
from email_handler.extractors import extract_tables_from_msg
```

This package layout changes the import paths: old top-level imports such as
`from schemas import TableSelector` are no longer provided.

Saved-MSG reading is Outlook-independent. Live Outlook access and saving use
the Windows pywin32 adapter.

## Latest Outlook message

Use the lightweight search when only the newest email is needed. It orders
filtered items by received time and reads no body or attachment data.

```python
from datetime import datetime
from email_handler.providers import OutlookProvider

provider = OutlookProvider()
matches = provider.latest_messages(
    folder="Inbox/Reports", subjects=["Sales", "Sales revised"],
    date_from=datetime(2026, 11, 1), exact_match=True,
)
if len(matches) == 1:
    provider.save_message_by_id(matches[0], "report.msg")
```

With `exact_match=True`, each subject is a separate, case-sensitive alternative.
Reply and forward prefixes count, including their spelling, order, spacing and
punctuation. For example, `subjects=["Sales", "RE: Sales"]` matches either
of those subjects and excludes `Re: Sales`, `RE: RE: Sales` and `Fwd: Sales`.
`latest_messages()` ignores surrounding whitespace on the Outlook subject
when comparing it and returns the original text.

With `exact_match=False`, each alternative is a case-insensitive substring.
`sales` finds all the examples above, while `Fwd: Sales` requires that whole
substring. The same prefix rules apply to subject filters in `filter_emails()`.

The optional local date and time bounds are inclusive.
The optional sender is an SMTP address. An empty list means no matches.
Two references indicate a tie for newest. Each reference holds entry ID,
store ID, received time and the full original subject, even on partial matches.
Use `extract_saved_attachment(archive, name, destination)`
to save a unique file from a native MSG with Outlook. It returns the count
of matching names and writes only when that count is one.

## Table selection

Positions are zero-based. `source_index` addresses every table in DOM order:

```python
from email_handler.schemas import TableSelector

TableSelector(source_index=1)
```

`occurrence` addresses matching tables after required-column filtering:

```python
from email_handler.schemas import TableSelector

TableSelector(
    required_columns=["Account", "Amount"],
    occurrence=0,
)
```

Omit `occurrence` to return all tables containing the required columns.

## Workflows

Live Outlook records must first be cached by `filter_emails`:

```python
from email_handler.providers import OutlookProvider

provider = OutlookProvider()
records = provider.filter_emails([query])[query.name].records
tables_by_email = provider.extract_tables(records, selector)
```

Saved MSG files do not require Outlook:

```python
from email_handler.extractors import extract_tables_from_msg

tables = extract_tables_from_msg("path/to/report.msg", selector)
```

Save a cached live message and replay it through the standalone reader:

```python
saved_path = provider.save_message(records[0], "path/to/report.msg")
tables = extract_tables_from_msg(saved_path, selector)
```

Both extraction paths return the same `ExtractedTable` Pydantic model.

## Pydantic first, DataFrames optional

Install the optional Polars integration when you want a DataFrame directly:

```text
python -m pip install "email-extractor[polars]"
```

```python
from email_handler.extractors import extracted_table_to_dataframe

frame = extracted_table_to_dataframe(tables[0])
```

The conversion preserves source column order and null cells. Duplicate column
names are made unique with numeric suffixes, so `colA, colA, colB, colB`
becomes `colA, colA_2, colB, colB_2`.

The library does not require pandas. A caller that already has pandas can also
convert at its own boundary:

```python
import pandas as pd

table = tables[0]
frame = pd.DataFrame(table.rows, columns=table.columns)
```

## Preconditions and errors

Live extraction and save_message require records cached by `filter_emails` on the same
provider. MSG paths must be existing regular `.msg` files. Saving requires an
existing parent directory and refuses overwrites.

The collision check occurs before Outlook `SaveAs`; callers with concurrent writers
targeting one new path must coordinate those writers externally.

To bound malformed or untrusted HTML, table expansion is limited to 10,000
logical columns. A table exceeding that limit raises `TableExtractionError`.

- `EmailNotInCacheError`: the record did not come from this provider instance.
- `DuplicateEmailKeysError`: two requested live records map to the same result key.
- `TableExtractionError`: live HTML access or parsing failed.
- `MessageFileReadError`: the saved MSG could not be decoded.
- `InvalidSavePathError`: the MSG destination is invalid.
- `MessageSaveError`: Outlook failed to save the cached message.

Saved-MSG path validation may also raise `FileNotFoundError`, `IsADirectoryError`,
or `ValueError`. Saving to a path that already exists raises `FileExistsError`.

The snippets above focus on the relevant calls. See
[examples/README.md](examples/README.md) for complete runnable commands.

## Capture mail without exporting an MSG

Pass a result from `OutlookProvider.latest_messages()` to
`provider.capture_message_by_id(reference, directory, requested)`. For an existing
MSG, call `email_handler.capture.capture_msg(path, directory, requested)` without
starting Outlook. Supply a new, empty private directory and a list of filenames.

Both return `metadata` and `errors`. Metadata contains the subject, sender,
sent time, To recipients and the complete list of attachment filenames.
The original HTML, when present, is written to `body.html`. A unique
case-insensitive match is saved as `attachment-N` using its zero-based position
in the metadata. Missing or ambiguous names produce no file. A failed write
adds the attachment name to `errors` and leaves siblings usable. Treat captured
HTML and files as untrusted. Discard the directory on capture failure.
