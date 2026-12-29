# E-Mail-Extractor · Project guide

A Python RPA script that connects to Gmail over IMAP (SSL), finds unread emails in a date range whose subject matches configured keywords, downloads their attachments to a local folder, labels processed messages in Gmail so they are not handled twice, and writes an audit log of what was processed or skipped.

[Open the README](./README.md)

## How the pieces fit together

Unread status narrows the IMAP search. Subject keywords and the processing label determine which messages proceed. The filesystem and mailbox update separately, so a failed label operation can leave a saved attachment eligible for another run.

## Workflow and verification

Search unread messages by date. Check the subject and bot label.

| Decision | Yes | No |
| --- | --- | --- |
| New keyword match? | Save attachments and label the message | Log the skipped message |

### Suggested check

Use a test mailbox with matching, unrelated and already processed messages. Run twice and compare file counts. Include repeated filenames and check the audit log before using a live mailbox.

## Source map

| Directory | Files |
| --- | --- |
| `.` | [MF-email-scrapper.py](./MF-email-scrapper.py) |

## Python classes and functions

Selected top-level definitions, in declaration order.

| Module | Definitions |
| --- | --- |
| [MF-email-scrapper.py](./MF-email-scrapper.py) | `getCurrentTimestamp`, `sanitize_filename`, `read_credentials`, `fetch_unprocessed_emails`, `process_emails` … |
