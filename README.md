# Web Data Report Mailer

A small, config-driven Python pipeline that **downloads a data file from a web portal,
splits it by a key column into one file per group, and emails each file to the right
recipient** — optionally appending your real Outlook signature.

Typical use: a portal exports one big spreadsheet every day; each department/station/region
should only get its own rows. This automates the whole download → split → send loop.

## How it works — 3 steps

| Step | Stage | What it does |
|------|-------|--------------|
| **Step 1** | **download** | Fetches the export URL (supports no-auth / HTTP Basic / bearer token / login-form + session cookie) and saves the raw file to `raw_dir`. |
| **Step 2** | **split** | Reads the raw table and writes one file per distinct value of `by_column` into `split_dir`. |
| **Step 3** | **mail** | For each split file, looks up the recipient in `recipients.csv`, builds an email, attaches the file, appends the Outlook signature, and either opens a draft for review or sends it. |

The mail stage uses **Outlook desktop via COM** (`pywin32`) on Windows, so mail is sent from
your normal Outlook profile with your normal signature.

## Setup

```bash
pip install -r requirements.txt
```

1. Copy `config.example.ini` → `config.ini` and fill in your values
   (URL, auth, paths, split column).
2. Copy `recipients.example.csv` → `recipients.csv` and map each group to an email.

> `config.ini` and `recipients.csv` hold your real URLs / credentials / addresses and are
> **git-ignored** — never commit them.

## Usage

```bash
python report_mailer.py                 # run the whole pipeline
python report_mailer.py --step download # just fetch the raw file
python report_mailer.py --step split    # just split the latest raw file
python report_mailer.py --step mail     # just send from existing split files
```

Set `auto_send = false` in the config to **open each email as a draft** for a human to review
before sending (recommended while you're setting it up); `true` sends automatically.

## Scheduling (run it automatically)

Out of the box this runs **on demand** — you start it yourself (Step 1 → 2 → 3). To run it
automatically on a schedule (e.g. every morning), wrap `python report_mailer.py` in a
**Windows Task Scheduler** task triggered at the time you want.

If you need help setting up automated scheduling, contact **nguyenhan.vincom@gmail.com**.

## The Outlook signature

Outlook stores signatures as `.htm` files in `%APPDATA%\Microsoft\Signatures`. The script reads
the first one and appends it to the HTML body, so you get your normal formatted signature without
recreating it. If you keep several signatures, edit `_outlook_signature()` to pick the one you want.

## Requirements

- Windows + Microsoft Outlook desktop (classic) for the **mail** stage
- Python 3.9+
- `requests`, `pandas`, `openpyxl`, `pywin32` (see `requirements.txt`)

The **download** and **split** stages are pure Python and run on any OS; only **mail** needs
Windows + Outlook.

## Notes

- This is a template you adapt to your portal. The download stage covers the common auth patterns,
  but a site behind SSO/MFA may need a different approach (e.g. an API token instead of a login form).
- Keep sample data only — real exports (`*.xlsx`, `*.csv`) are git-ignored by the repo root
  `.gitignore`.
