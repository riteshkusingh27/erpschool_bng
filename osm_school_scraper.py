"""OpenStreetMap/Overpass-based Bangalore school collector (no API key).

Notes:
- Uses Overpass API (open, keyless) to query OSM data for schools in a Bangalore bounding box.
- OSM rarely contains emails; when a website exists, a best-effort email extraction is attempted.
- Output: Excel file `bangalore_schools_osm.xlsx` with name, address, phone, email (if found), website, coords, and OSM ids.
"""

import logging
import re
import time
from typing import Dict, List, Tuple, Any

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

OVERPASS_URLS = [
    "https://overpass-api.de/api/interpreter",
    "https://overpass.kumi.systems/api/interpreter",
    "https://lz4.overpass-api.de/api/interpreter",
]

# South, West, North, East bounds focusing on Bangalore city core
BBOX_BANGALORE: Tuple[float, float, float, float] = (12.85, 77.45, 13.05, 77.72)
OUTPUT_XLSX = "bangalore_schools_osm_new.xlsx"
MAX_WEBSITE_FETCH = 200  # cap website crawls to stay polite
HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; SchoolScraper/1.0)"}
SESSION = requests.Session()
SESSION.headers.update(HTTP_HEADERS)


def build_query(bbox: Tuple[float, float, float, float]) -> str:
    south, west, north, east = bbox
    return f"""
[out:json][timeout:60];
(
  node["amenity"="school"]({south},{west},{north},{east});
  way["amenity"="school"]({south},{west},{north},{east});
  relation["amenity"="school"]({south},{west},{north},{east});
);
out center tags;
"""


def fetch_overpass(query: str) -> Dict[str, Any]:
    for url in OVERPASS_URLS:
        try:
            logging.info("Querying Overpass at %s", url)
            resp = SESSION.post(url, data={"data": query}, timeout=90)
            resp.raise_for_status()
            data = resp.json()
            if "elements" in data:
                return data
        except requests.RequestException as exc:
            logging.warning("Overpass request failed at %s: %s", url, exc)
            time.sleep(2)
    raise RuntimeError("All Overpass endpoints failed")


PHONE_PATTERN = re.compile(r"\+?\d[\d\s().-]{7,}")


def extract_contact_from_url(url: str) -> Tuple[str, str]:
    """Fetch a URL and try to locate email/phone (email preferred)."""
    if not url.startswith("http"):
        return "", ""
    try:
        resp = SESSION.get(url, timeout=6)
        if resp.status_code == 429:
            time.sleep(1)
            resp = SESSION.get(url, timeout=6)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        mail_link = soup.select_one("a[href^='mailto:']")
        if mail_link and mail_link.get("href"):
            return mail_link.get("href").replace("mailto:", "").strip(), ""
        # Fallback: regex over visible text
        text = soup.get_text(" ", strip=True)
        match = re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text)
        if match:
            return match.group(0), ""
        phone_match = PHONE_PATTERN.search(text)
        if phone_match:
            return "", phone_match.group(0).strip()
    except (requests.RequestException, TimeoutError):
        logging.debug("Contact scrape failed for %s", url)
    return "", ""


def normalize_element(el: Dict[str, Any]) -> Dict[str, Any]:
    tags = el.get("tags", {})
    lat = el.get("lat") or el.get("center", {}).get("lat")
    lon = el.get("lon") or el.get("center", {}).get("lon")
    addr_parts = [
        tags.get("addr:housename"),
        tags.get("addr:housenumber"),
        tags.get("addr:street"),
        tags.get("addr:suburb"),
        tags.get("addr:city"),
        tags.get("addr:state"),
        tags.get("addr:postcode"),
    ]
    addr = ", ".join([p for p in addr_parts if p])
    return {
        "name": tags.get("name", ""),
        "address": addr,
        "phone": tags.get("contact:phone") or tags.get("phone", ""),
        "email": tags.get("contact:email") or tags.get("email", ""),
        "website": tags.get("contact:website") or tags.get("website", ""),
        "lat": lat,
        "lon": lon,
        "osm_type": el.get("type", ""),
        "osm_id": el.get("id", ""),
        "source": "OSM Overpass",
    }


def collect_bangalore_schools() -> List[Dict[str, Any]]:
    query = build_query(BBOX_BANGALORE)
    data = fetch_overpass(query)
    elems = data.get("elements", [])
    logging.info("Received %s OSM elements", len(elems))
    records: List[Dict[str, Any]] = []
    seen = set()
    for el in elems:
        rec = normalize_element(el)
        key = (rec["name"], rec["lat"], rec["lon"])
        if key in seen:
            continue
        seen.add(key)
        records.append(rec)
    logging.info("Kept %s unique records", len(records))
    return records


def enrich_emails(records: List[Dict[str, Any]], max_website_fetch: int = MAX_WEBSITE_FETCH) -> None:
    count = 0
    for rec in records:
        if rec.get("email") or not rec.get("website"):
            continue
        if count >= max_website_fetch:
            break
        base = rec["website"].rstrip("/")
        targets = [base]
        for suffix in ["contact", "contact-us", "contactus", "about", "about-us"]:
            targets.append(f"{base}/{suffix}")
        for target in targets:
            if count >= max_website_fetch:
                break
            email, phone = extract_contact_from_url(target)
            count += 1
            if email:
                rec["email"] = email
                break
            if phone and not rec.get("phone"):
                rec["phone"] = phone
            time.sleep(0.3)
    logging.info("Attempted website email fetch via %s requests", count)


def write_excel(records: List[Dict[str, Any]], path: str = OUTPUT_XLSX) -> None:
    if not records:
        logging.warning("No records to write")
        return
    wb = Workbook()
    ws = wb.active
    ws.title = "schools"
    headers = list(records[0].keys())
    ws.append(headers)
    for rec in records:
        ws.append([rec.get(h, "") for h in headers])
    try:
        wb.save(path)
        logging.info("Wrote %s records to %s", len(records), path)
    except PermissionError:
        fallback = path.replace(".xlsx", "_new.xlsx")
        wb.save(fallback)
        logging.warning("Permission denied writing %s; wrote to %s instead", path, fallback)


def main():
    records = collect_bangalore_schools()
    enrich_emails(records)
    write_excel(records, OUTPUT_XLSX)


if __name__ == "__main__":
    main()
