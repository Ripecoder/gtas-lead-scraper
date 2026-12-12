#!/usr/bin/env python3
"""Linux Chrome Profile WhatsApp Draft Drip Launcher."""
import argparse
import shutil
import subprocess
import random
import time
import datetime
from urllib.parse import quote
from pathlib import Path

import openpyxl

CHROME_CANDIDATES = ["google-chrome", "google-chrome-stable", "chromium", "chromium-browser"]
REQUIRED_COLUMNS = ["phone", "company_name", "address", "hub", "status", "opened_at"]

TEMPLATES = [
    "Namaste {company_name} ji, I built a simple offline Windows software for transporters to make Bilty PDFs & send on WhatsApp in 10 seconds—no monthly fees. Can I share a quick 60-sec demo video here?",
    "Hello {company_name} team, still making LRs in Excel or manual books? I made a one-time offline PC tool that saves party details, calculates To-Pay/Paid/TBB totals for your CA, and prints Bilty PDFs in seconds. May I send a short video?",
    "Namaste {company_name} ji, built an offline Bilty/LR generator for Windows PCs (no internet or monthly subscription needed). Can I send you a 1-minute video to check if it suits your office?",
    "Hello {company_name} ji, made a fast offline Bilty PDF & party ledger tool for road transporters—one-time setup, zero monthly charges. Can I share a quick demo video?",
]


def find_chrome():
    for name in CHROME_CANDIDATES:
        path = shutil.which(name)
        if path:
            return path
    return None


def normalize_phone(raw):
    if raw is None:
        return ""
    digits = "".join(ch for ch in str(raw) if ch.isdigit())
    if not digits:
        return ""
    if digits.startswith("91") and len(digits) == 12:
        return digits
    if digits.startswith("0") and len(digits) == 11:
        return "91" + digits[1:]
    if len(digits) == 10:
        return "91" + digits
    if digits.startswith("91") and len(digits) > 12:
        return digits[:12]
    return digits


def is_pending(status):
    if status is None:
        return True
    return str(status).strip().lower() in ("", "pending")


def main():
    parser = argparse.ArgumentParser(description="Launch WhatsApp Web drafts per lead in a Chrome profile")
    parser.add_argument("--file", required=True, help="Path to the user's dedicated Excel file (e.g., leads_1.xlsx)")
    parser.add_argument("--profile", required=True, help="Chrome profile folder name (e.g., Default, Profile 1)")
    parser.add_argument("--limit", type=int, default=25, help="Max leads to process (default: 25)")
    args = parser.parse_args()

    chrome_bin = find_chrome()
    if not chrome_bin:
        raise SystemExit(
            "Error: Chrome/Chromium binary not found. Checked: "
            + ", ".join(CHROME_CANDIDATES)
        )

    file_path = Path(args.file)
    if not file_path.exists():
        raise SystemExit(f"Error: file not found: {file_path}")

    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("No rows found.")
        return

    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    col_idx = {name: i for i, name in enumerate(header)}
    for col in REQUIRED_COLUMNS:
        if col not in col_idx:
            raise SystemExit(f"Error: missing required column '{col}' in {file_path}")

    phone_i = col_idx["phone"]
    company_i = col_idx["company_name"]
    status_i = col_idx["status"]
    opened_i = col_idx["opened_at"]

    batch = []
    for r in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        if is_pending(r[status_i] if status_i < len(r) else None):
            batch.append(r)
        if len(batch) >= args.limit:
            break

    total = len(batch)
    if total == 0:
        print("No pending leads to process.")
        return

    for i, r in enumerate(batch, 1):
        phone = r[phone_i] if phone_i < len(r) else None
        company = r[company_i] if company_i < len(r) else ""
        company = "" if company is None else str(company)
        nphone = normalize_phone(phone)
        if not nphone:
            print(f"[{args.profile} | {i}/{total}] Skipping ({company}) ({phone}) — invalid phone")
            continue

        template = random.choice(TEMPLATES)
        msg = template.format(company_name=company)
        encoded = quote(msg)
        url = f"https://web.whatsapp.com/send?phone={nphone}&text={encoded}"

        subprocess.Popen(
            [chrome_bin, f"--profile-directory={args.profile}", url],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )

        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ws.cell(row=i + 1, column=status_i + 1, value="opened")
        ws.cell(row=i + 1, column=opened_i + 1, value=now)
        wb.save(file_path)

        if i < total:
            interval = random.randint(240, 480)
            mins = interval // 60
            secs = interval % 60
            print(
                f"[{args.profile} | {i}/{total}] Draft opened for {company} ({nphone}) "
                f"| Next in {mins}m {secs}s."
            )
            time.sleep(interval)
        else:
            print(f"[{args.profile} | {i}/{total}] Draft opened for {company} ({nphone}) | Done.")


if __name__ == "__main__":
    main()
