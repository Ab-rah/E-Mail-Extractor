# Gmail Attachment Extractor

A Python RPA script that connects to Gmail over IMAP (SSL), finds unread emails in a date range whose subject matches configured keywords, downloads their attachments to a local folder, labels processed messages in Gmail so they are not handled twice, and writes an audit log of what was processed or skipped.

> **Status:** Early workplace automation script (2024), written for one specific recurring email workflow. The approach generalises, but the keywords, dates, and file paths in the committed script are specific to that original use and must be changed before reuse.

[Project guide and source map](./project.md)

## How it works

```mermaid
flowchart TD
    A[config.yml<br/>mailbox credentials] --> B[MF-email-scrapper.py]
    B --> C[Gmail IMAP<br/>SSL login]
    C --> D[Search UNSEEN<br/>in date range]
    D --> E{Subject matches<br/>keywords?}
    E -- No --> F[Log: skipped]
    E -- Yes --> G{Already labelled<br/>ProcessedByBOT?}
    G -- Yes --> F
    G -- No --> H[Download attachments<br/>sanitised filenames]
    H --> I[Apply Gmail label<br/>ProcessedByBOT]
    I --> J[Audit log file]
```

## Workflow and verification

```mermaid
flowchart TD
    A(["Search unread messages by date"]) --> B["Check the subject and bot label"]
    B --> C{"New keyword match?"}
    C -->|Yes| D["Save attachments and label the message"]
    C -->|No| E["Log the skipped message"]
    style A fill:#164e63,color:#fff,stroke:#0891b2
    style C fill:#fef3c7,color:#78350f,stroke:#b45309
```

**Suggested check** — Use a test mailbox with matching, unrelated and already processed messages. Run twice and compare file counts. Include repeated filenames and check the audit log before using a live mailbox.

## Features

- Secure IMAP connection to Gmail (`imaplib.IMAP4_SSL`) with credentials read from a local YAML config file — no credentials are stored in the script itself
- Searches unread mail within a configurable date window using `BODY.PEEK[]`, so fetching does not mark messages as read
- Filters by subject keywords (case-insensitive)
- Downloads attachments with filenames sanitised against invalid filesystem characters
- Idempotency via a Gmail label (`ProcessedByBOT`): already-processed messages are skipped on later runs
- Structured audit logging of processed and skipped messages with reasons

## Tech stack

- Python 3 standard library: `imaplib`, `email`, `re`, `logging`, `datetime`
- PyYAML for configuration

## Setup

```bash
pip install pyyaml
```

Create a `config.yml` next to the script (it is intentionally not in the repository — never commit it):

```yaml
email:
  user: "you@example.com"
  password: "your-app-password"
```

Use a Gmail app password (with 2-Step Verification enabled) rather than your account password.

Then edit the script's configuration values for your environment: the log file path, the attachment output folder (both are machine-specific absolute paths in the committed version), the subject keywords, and the search start date.

## Usage

```bash
python MF-email-scrapper.py
```

Matching attachments are saved to the configured folder, processed messages receive the `ProcessedByBOT` label, and a summary is written to the log file.

## Project structure

```text
.
├── MF-email-scrapper.py   # IMAP search, filtering, attachment download, labelling
└── README.md
```

## Limitations / next steps

- Paths, keywords, and the start date are hard-coded; externalising them into the YAML config would make the script reusable.
- No `requirements.txt` or example config file is committed yet.
- The log records message subjects and senders — treat log files as sensitive and keep them out of version control.
- Attachment filenames can collide and overwrite earlier downloads; there is no deduplication beyond the Gmail label.

## Component architecture

```mermaid
flowchart TD
    A["Mailbox settings"] --> B["Python IMAP client"]
    B --> C["Gmail messages and labels"]
    B --> D["Local attachments and logs"]
    style B fill:#164e63,color:#fff,stroke:#0891b2
```
