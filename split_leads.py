#!/usr/bin/env python3
"""Split pending leads from leads.xlsx into 4 evenly sized Excel files."""
import argparse
import openpyxl
from pathlib import Path

REQUIRED_COLUMNS = ["phone", "company_name", "address", "hub", "status", "opened_at"]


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
    parser = argparse.ArgumentParser(description="Split leads.xlsx into 4 separate files")
    parser.add_argument("--input", default="leads.xlsx", help="Source Excel file (default: leads.xlsx)")
    args = parser.parse_args()

    src = Path(args.input)
    if not src.exists():
        raise SystemExit(f"Error: source file not found: {src}")

    wb = openpyxl.load_workbook(src)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise SystemExit("Error: source file is empty")

    header = [str(c).strip() if c is not None else "" for c in rows[0]]
    col_idx = {name: i for i, name in enumerate(header)}
    for col in REQUIRED_COLUMNS:
        if col not in col_idx:
            raise SystemExit(f"Error: missing required column '{col}' in {src}")

    phone_i = col_idx["phone"]
    status_i = col_idx["status"]

    leads = []
    seen = set()
    for r in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        if not is_pending(r[status_i] if status_i < len(r) else None):
            continue
        phone = r[phone_i] if phone_i < len(r) else None
        nphone = normalize_phone(phone)
        if not nphone or nphone in seen:
            continue
        seen.add(nphone)
        leads.append(r)

    total = len(leads)
    print(f"Pending leads after dedup: {total}")

    base = total // 4
    rem = total % 4
    sizes = [base + (1 if i < rem else 0) for i in range(4)]

    start = 0
    for idx, size in enumerate(sizes, 1):
        chunk = leads[start:start + size]
        start += size
        out = Path(f"leads_{idx}.xlsx")
        owb = openpyxl.Workbook()
        ows = owb.active
        ows.append(header)
        for r in chunk:
            ows.append([r[col_idx[name]] if col_idx[name] < len(r) else None for name in header])
        owb.save(out)
        print(f"{out}: {len(chunk)} rows")


if __name__ == "__main__":
    main()
