#!/usr/bin/env python3
"""scrape_gtas.py

Standalone scraper that builds a 10,000-lead Excel database (leads.xlsx)
from Google Maps results for a 45-hub x 8-keyword matrix using
playwright.sync_api and openpyxl.

Features:
- Resume support via completed_queries.txt (skips finished (hub, keyword) pairs).
- Strict mobile filter: keeps only Indian mobile numbers (first digit 6-9),
  formatted as 91XXXXXXXXXX, discarding landlines / missing numbers.
- Zero-duplicate leads.xlsx sync using a seen_phones set.
- Round-robin assignment across founder1..founder4, status="pending".
- Progress printed after every query; workbook saved after every query.
"""

import os
import re
import sys
import time
import urllib.parse
from datetime import datetime

from openpyxl import Workbook, load_workbook

from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# --------------------------------------------------------------------------- #
# Constants
# --------------------------------------------------------------------------- #

KEYWORDS = [
    "Goods Transport Agency",
    "Transport Company",
    "Roadlines",
    "Goods Carriers",
    "Cargo Movers",
    "Transport Contractors",
    "Parcel Service",
    "Freight Carriers",
]

HUBS = [
    "Bhiwandi",
    "Kalamboli",
    "Masjid Bunder Mumbai",
    "Wadala Mumbai",
    "Vasai",
    "Boisar",
    "Thane",
    "Turbhe Navi Mumbai",
    "Taloja",
    "Panvel",
    "Andheri East Mumbai",
    "Sakinaka Mumbai",
    "Pune",
    "Chakan Pune",
    "Pimpri Chinchwad",
    "Nashik",
    "Aurangabad",
    "Nagpur",
    "Kolhapur",
    "Sangli",
    "Solapur",
    "Jalgaon",
    "Vapi",
    "Surat",
    "Ankleshwar",
    "Vadodara",
    "Ahmedabad",
    "Rajkot",
    "Gandhidham",
    "Morbi",
    "Mehsana",
    "Bharuch",
    "Indore",
    "Pithampur",
    "Jaipur",
    "Gurugram",
    "Faridabad",
    "Ghaziabad",
    "Noida",
    "Ludhiana",
    "Kanpur",
    "Lucknow",
    "Raipur",
    "Bhopal",
    "Jodhpur",
]

ASSIGNEES = ["founder1", "founder2", "founder3", "founder4"]

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_PATH = os.path.join(SCRIPT_DIR, "leads.xlsx")
COMPLETED_PATH = os.path.join(SCRIPT_DIR, "completed_queries.txt")

HEADLESS = False
MOBILE_PREFIXES = ("6", "7", "8", "9")
SCROLL_COUNT_MIN = 8
SCROLL_COUNT_MAX = 10
CLICK_WAIT_MIN = 1.2
CLICK_WAIT_MAX = 2.2
END_OF_LIST_MARKERS = [
    "You've reached the end of the list",
    "You have reached the end of the list",
    "All results have been displayed",
]

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)

COLUMNS = ["phone", "company_name", "address", "hub", "assigned_to", "status", "opened_at"]


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #

def load_completed_pairs():
    """Return a set of (hub, keyword) tuples already finished."""
    pairs = set()
    if os.path.exists(COMPLETED_PATH):
        with open(COMPLETED_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                if "\t" in line:
                    hub, keyword = line.split("\t", 1)
                else:
                    parts = line.split("||", 1)
                    hub, keyword = parts if len(parts) == 2 else ("", line)
                pairs.add((hub, keyword))
    return pairs


def record_completed_pair(hub, keyword):
    with open(COMPLETED_PATH, "a", encoding="utf-8") as f:
        f.write(f"{hub}\t{keyword}\n")


def normalize_phone(raw):
    """Return '91XXXXXXXXXX' for a valid Indian mobile, else None."""
    if not raw:
        return None
    digits = re.sub(r"\D", "", raw)
    if len(digits) < 10:
        return None
    last_ten = digits[-10:]
    if last_ten[0] not in MOBILE_PREFIXES:
        return None
    return "91" + last_ten


def init_workbook():
    """Load existing leads.xlsx or create a new one with headers."""
    if os.path.exists(EXCEL_PATH):
        wb = load_workbook(EXCEL_PATH)
        ws = wb.active
        if ws.max_row == 1 and all(
            (ws.cell(row=1, column=c).value or "").strip() == ""
            for c in range(1, len(COLUMNS) + 1)
        ):
            for c, col in enumerate(COLUMNS, start=1):
                ws.cell(row=1, column=c, value=col)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Leads"
        for c, col in enumerate(COLUMNS, start=1):
            ws.cell(row=1, column=c, value=col)
        wb.save(EXCEL_PATH)
    return wb, ws


def load_seen_phones(ws):
    seen = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        phone = row[0]
        if phone:
            seen.add(str(phone).strip())
    return seen


def append_lead(ws, wb, phone, company_name, address, hub, assignee_index):
    ws.append(
        [
            phone,
            company_name or "",
            address or "",
            hub,
            ASSIGNEES[assignee_index % len(ASSIGNEES)],
            "pending",
            "",
        ]
    )
    wb.save(EXCEL_PATH)


# --------------------------------------------------------------------------- #
# Playwright extraction
# --------------------------------------------------------------------------- #

def extract_leads_from_page(page, keyword, hub, seen_phones, wb, ws, query_index, total_queries, assignee_index):
    """Click each result card, extract details, append unique leads.

    Returns the updated assignee_index (for round-robin cycling).
    """
    added = 0

    # Scroll the left feed to load listings.
    feed_selector = 'div[role="feed"]'
    feed = page.query_selector(feed_selector)
    scrolls = 0
    max_scrolls = SCROLL_COUNT_MAX
    while scrolls < max_scrolls:
        if feed:
            page.evaluate("(el) => el.scrollTop = el.scrollHeight", feed)
        else:
            page.evaluate("window.scrollBy(0, 1000)")
        scrolls += 1
        time.sleep(1.0)

        # Stop early if end-of-list marker appears.
        body_text = page.locator("body").inner_text()
        if any(marker in body_text for marker in END_OF_LIST_MARKERS):
            break

    cards = page.query_selector_all("a.hfpxzc")
    print(f"    [{query_index}/{total_queries}] {len(cards)} result cards found for '{hub}'")

    for idx, card in enumerate(cards):
        try:
            card.click()
        except Exception:
            continue

        wait_time = CLICK_WAIT_MIN + (CLICK_WAIT_MAX - CLICK_WAIT_MIN) * (idx % 3) / 3.0
        time.sleep(wait_time)

        try:
            name_el = page.query_selector('h1.DUwDvf, h1.fontHeadlineLarge, h1')
            company_name = name_el.inner_text().strip() if name_el else ""

            address_el = page.query_selector('button[data-item-id^="address:"]')
            address = address_el.inner_text().strip() if address_el else ""

            phone_el = page.query_selector('button[data-item-id^="phone:"]')
            raw_phone = phone_el.inner_text().strip() if phone_el else ""
        except Exception:
            company_name = ""
            address = ""
            raw_phone = ""

        phone = normalize_phone(raw_phone)
        if not phone:
            continue
        if phone in seen_phones:
            continue

        seen_phones.add(phone)
        append_lead(ws, wb, phone, company_name, address, hub, assignee_index)
        assignee_index += 1
        added += 1

        print(
            f"[Query {query_index}/{total_queries}] {keyword} in {hub} -> +{added} new | "
            f"Total Unique Leads: {len(seen_phones)}"
        )
    return assignee_index


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #

def main():
    total_queries = len(HUBS) * len(KEYWORDS)
    completed_pairs = load_completed_pairs()
    wb, ws = init_workbook()
    seen_phones = load_seen_phones(ws)
    print(f"Resuming: {len(completed_pairs)} queries already completed.")
    print(f"Existing unique leads in workbook: {len(seen_phones)}")

    query_index = 0
    assignee_index = 0

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS, args=["--no-sandbox", "--disable-dev-shm-usage"])
        context = browser.new_context(user_agent=USER_AGENT)
        page = context.new_page()

        for hub in HUBS:
            for keyword in KEYWORDS:
                query_index += 1
                pair = (hub, keyword)
                if pair in completed_pairs:
                    print(f"[Query {query_index}/{total_queries}] SKIP (already done): {keyword} in {hub}")
                    continue

                url = (
                    "https://www.google.com/maps/search/"
                    + urllib.parse.quote(keyword + " in " + hub)
                )
                print(f"[Query {query_index}/{total_queries}] {keyword} in {hub}")
                try:
                    page.goto(url, wait_until="domcontentloaded", timeout=60000)
                except PlaywrightTimeoutError:
                    print(f"    Timeout loading page; marking as completed and skipping.")
                    record_completed_pair(hub, keyword)
                    continue

                time.sleep(3.0)

                # Accept consent dialog if present.
                try:
                    consent = page.query_selector('button:has-text("I agree")') or page.query_selector(
                        'button:has-text("Accept all")'
                    )
                    if consent:
                        consent.click()
                        time.sleep(1.0)
                except Exception:
                    pass

                assignee_index = extract_leads_from_page(
                    page, keyword, hub, seen_phones, wb, ws, query_index, total_queries, assignee_index
                )

                wb.save(EXCEL_PATH)
                record_completed_pair(hub, keyword)

        context.close()
        browser.close()

    wb.save(EXCEL_PATH)
    print(f"Done. Total unique leads: {len(seen_phones)} saved to {EXCEL_PATH}")


if __name__ == "__main__":
    main()
