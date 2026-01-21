"""Enrich a list of schools with best-effort emails/phones from their websites.

Usage:
1) Create schools_input.csv with columns: name,website (phone/email optional).
2) Run: python email_enricher.py
3) Output: schools_with_contacts.xlsx

Notes:
- Works best when the input provides a valid website per school.
- The script fetches the home page and common contact/about paths, preferring email; falls back to phone if no email is found.
- No search engine scraping is performed; if a website is missing, it cannot guess reliably.
"""

import csv
import logging
import re
import time
from pathlib import Path
from typing import Dict, List, Tuple

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

INPUT_CSV = Path("schools_input.csv")
OUTPUT_XLSX = Path("schools_with_contacts.xlsx")
MAX_REQUESTS = 400  # total page fetches across all schools
DELAY_SEC = 0.3

HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; SchoolEmailEnricher/1.0)"}
SESSION = requests.Session()
SESSION.headers.update(HTTP_HEADERS)

EMAIL_PATTERN = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_PATTERN = re.compile(r"\+?\d[\d\s().-]{7,}")

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")


def load_rows(path: Path) -> List[Dict[str, str]]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    with path.open(newline="", encoding="utf-8") as fh:
        reader = csv.DictReader(fh)
        return [dict(row) for row in reader]


def extract_contact_from_url(url: str) -> Tuple[str, str]:
    """Fetch a URL and try to locate email/phone (email preferred)."""
    if not url or not url.startswith("http"):
        return "", ""
    try:
        resp = SESSION.get(url, timeout=8)
        if resp.status_code == 429:
            time.sleep(1)
            resp = SESSION.get(url, timeout=8)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        mail_link = soup.select_one("a[href^='mailto:']")
        if mail_link and mail_link.get("href"):
            return mail_link.get("href").replace("mailto:", "").strip(), ""
        text = soup.get_text(" ", strip=True)
        email_match = EMAIL_PATTERN.search(text)
        if email_match:
            return email_match.group(0), ""
        phone_match = PHONE_PATTERN.search(text)
        if phone_match:
            return "", phone_match.group(0).strip()
    except requests.RequestException:
        logging.debug("Contact scrape failed for %s", url)
    return "", ""


def build_targets(website: str) -> List[str]:
    base = website.rstrip("/")
    suffixes = ["", "contact", "contact-us", "contactus", "about", "about-us"]
    return [f"{base}/{s}" if s else base for s in suffixes]


def enrich_rows(rows: List[Dict[str, str]]) -> None:
    request_count = 0
    for row in rows:
        if request_count >= MAX_REQUESTS:
            break
        if row.get("email"):
            continue
        website = (row.get("website") or "").strip()
        if not website:
            continue
        targets = build_targets(website)
        for target in targets:
            if request_count >= MAX_REQUESTS:
                break
            email, phone = extract_contact_from_url(target)
            request_count += 1
            if email:
                row["email"] = email
                break
            if phone and not row.get("phone"):
                row["phone"] = phone
            time.sleep(DELAY_SEC)
    logging.info("Attempted %s page fetches during enrichment", request_count)


def write_excel(rows: List[Dict[str, str]], path: Path) -> None:
    if not rows:
        logging.warning("No rows to write")
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "schools"
    headers = list(rows[0].keys())
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])
    wb.save(path)
    logging.info("Wrote %s rows to %s", len(rows), path)


def main():
    rows = load_rows(INPUT_CSV)
    enrich_rows(rows)
    write_excel(rows, OUTPUT_XLSX)


if __name__ == "__main__":
    main()
