"""
web-data-report-mailer
=======================

Download a data file from a web portal, split it by a key column into one file
per group, and email each group's file to the right recipient -- optionally
appending your real Outlook signature.

Everything environment-specific (URLs, credentials, paths, recipients) lives in
`config.ini`, which is git-ignored. This file contains NO secrets.

Usage:
    python report_mailer.py                 # run the whole pipeline
    python report_mailer.py --step download # run a single stage
    python report_mailer.py --step split
    python report_mailer.py --step mail

Stages:
    1. download  -> save the raw file to config[output].raw_dir
    2. split     -> one file per distinct value of config[split].by_column
    3. mail      -> one email per split file, recipient from recipients_csv
"""

from __future__ import annotations

import argparse
import configparser
import csv
import datetime as dt
import os
import sys
from pathlib import Path

import requests
import pandas as pd


# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
def load_config(path: str = "config.ini") -> configparser.ConfigParser:
    cfg_path = Path(__file__).with_name(path)
    if not cfg_path.exists():
        sys.exit(
            f"Config not found: {cfg_path}\n"
            "Copy config.example.ini to config.ini and fill in your values."
        )
    cfg = configparser.ConfigParser()
    cfg.read(cfg_path, encoding="utf-8")
    return cfg


# ---------------------------------------------------------------------------
# 1. Download
# ---------------------------------------------------------------------------
def download(cfg: configparser.ConfigParser) -> Path:
    d = cfg["download"]
    session = requests.Session()
    auth_mode = d.get("auth", "none").lower()

    if auth_mode == "form":
        # Log in first so the session gets an auth cookie.
        session.post(
            d["login_url"],
            data={
                d["login_user_field"]: d["username"],
                d["login_pass_field"]: d["password"],
            },
            timeout=60,
        ).raise_for_status()
        resp = session.get(d["url"], timeout=120)
    elif auth_mode == "basic":
        resp = session.get(d["url"], auth=(d["username"], d["password"]), timeout=120)
    elif auth_mode == "token":
        resp = session.get(
            d["url"],
            headers={"Authorization": f"Bearer {d['token']}"},
            timeout=120,
        )
    else:  # none
        resp = session.get(d["url"], timeout=120)

    resp.raise_for_status()

    raw_dir = Path(cfg["output"]["raw_dir"])
    raw_dir.mkdir(parents=True, exist_ok=True)
    ext = "csv" if "csv" in resp.headers.get("content-type", "") else "xlsx"
    out = raw_dir / f"report_{dt.date.today():%Y%m%d}.{ext}"
    out.write_bytes(resp.content)
    print(f"[download] saved {out} ({len(resp.content):,} bytes)")
    return out


def _latest_raw(cfg: configparser.ConfigParser) -> Path:
    raw_dir = Path(cfg["output"]["raw_dir"])
    files = sorted(raw_dir.glob("report_*.*"))
    if not files:
        sys.exit(f"No raw file in {raw_dir}. Run the download step first.")
    return files[-1]


# ---------------------------------------------------------------------------
# 2. Split
# ---------------------------------------------------------------------------
def _read_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".csv":
        return pd.read_csv(path)
    return pd.read_excel(path)


def split(cfg: configparser.ConfigParser, raw: Path | None = None) -> list[Path]:
    raw = raw or _latest_raw(cfg)
    by_col = cfg["split"]["by_column"]
    fmt = cfg["split"].get("format", "xlsx").lower()

    df = _read_table(raw)
    if by_col not in df.columns:
        sys.exit(f"Column '{by_col}' not found. Available: {list(df.columns)}")

    split_dir = Path(cfg["output"]["split_dir"])
    split_dir.mkdir(parents=True, exist_ok=True)

    outputs: list[Path] = []
    for group, part in df.groupby(by_col):
        safe = "".join(c if c.isalnum() or c in " -_" else "_" for c in str(group))
        out = split_dir / f"{safe}.{fmt}"
        if fmt == "csv":
            part.to_csv(out, index=False, encoding="utf-8-sig")
        else:
            part.to_excel(out, index=False)
        outputs.append(out)
        print(f"[split] {group}: {len(part)} rows -> {out.name}")
    return outputs


# ---------------------------------------------------------------------------
# 3. Mail (Outlook COM, Windows only)
# ---------------------------------------------------------------------------
def _outlook_signature() -> str:
    """Return the default Outlook signature as HTML, or '' if none found.

    Outlook stores signatures as .htm files in %APPDATA%\\Microsoft\\Signatures.
    We just read the first one; adjust if you keep several.
    """
    sig_dir = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Signatures"
    if not sig_dir.exists():
        return ""
    htm = sorted(sig_dir.glob("*.htm"))
    if not htm:
        return ""
    # Outlook signatures are usually windows-1252 / utf-8; be forgiving.
    return htm[0].read_text(encoding="utf-8", errors="ignore")


def _recipient_map(cfg: configparser.ConfigParser) -> dict[str, str]:
    mapping: dict[str, str] = {}
    with open(cfg["mail"]["recipients_csv"], encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            mapping[row["group"].strip()] = row["email"].strip()
    return mapping


def mail(cfg: configparser.ConfigParser, files: list[Path] | None = None) -> None:
    import win32com.client  # imported here so non-Windows can still run split/download

    m = cfg["mail"]
    files = files or sorted(Path(cfg["output"]["split_dir"]).glob("*"))
    recipients = _recipient_map(cfg)
    signature = _outlook_signature() if m.getboolean("use_outlook_signature") else ""
    auto_send = m.getboolean("auto_send")

    outlook = win32com.client.Dispatch("Outlook.Application")
    today = f"{dt.date.today():%d/%m/%Y}"

    for f in files:
        group = f.stem
        to = recipients.get(group)
        if not to:
            print(f"[mail] no recipient for '{group}', skipped")
            continue

        item = outlook.CreateItem(0)  # 0 = olMailItem
        item.To = to
        item.Subject = m["subject_template"].format(group=group, date=today)
        body = f"<p>Please find attached the report for <b>{group}</b>.</p>"
        item.HTMLBody = body + signature  # signature already has its own styling
        item.Attachments.Add(str(f.resolve()))

        if auto_send:
            item.Send()
            print(f"[mail] sent to {to}: {f.name}")
        else:
            item.Display()  # open the draft for a human to review/send
            print(f"[mail] draft opened for {to}: {f.name}")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument(
        "--step",
        choices=["download", "split", "mail", "all"],
        default="all",
        help="Run a single stage, or the whole pipeline (default).",
    )
    args = ap.parse_args()
    cfg = load_config()

    if args.step in ("download", "all"):
        raw = download(cfg)
    else:
        raw = None

    if args.step in ("split", "all"):
        files = split(cfg, raw)
    else:
        files = None

    if args.step in ("mail", "all"):
        mail(cfg, files)


if __name__ == "__main__":
    main()
