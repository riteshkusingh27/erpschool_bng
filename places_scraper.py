"""Google Places-based Bangalore school collector with contact enrichment.

- Uses the official Places API (Nearby Search + Details) across a grid to cover Bangalore fully.
- Adds best-effort email/phone extraction from school websites (contact/about pages, mailto + regex fallback).
- Outputs Excel `bangalore_schools_places.xlsx` with region bucket (N/S/E/W/C) and raw fields.
"""

import os
import time
import logging
import re
from typing import Dict, List, Optional, Tuple, Any

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")

API_KEY = os.getenv("GOOGLE_MAPS_API_KEY")
BASE_NEARBY_URL = "https://maps.googleapis.com/maps/api/place/nearbysearch/json"
BASE_DETAILS_URL = "https://maps.googleapis.com/maps/api/place/details/json"
OUTPUT_XLSX = "bangalore_schools_places.xlsx"

# Grid over Bangalore to avoid the 60-result cap of a single NearbySearch.
BBOX = (12.85, 77.45, 13.05, 77.72)  # south, west, north, east
GRID_LAT = [12.85, 12.93, 13.01]
GRID_LNG = [77.45, 77.58, 77.71]
SEARCH_RADIUS_METERS = 8000

HTTP_HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; PlacesSchoolScraper/1.0)"}
SESSION = requests.Session()
SESSION.headers.update(HTTP_HEADERS)

EMAIL_PATTERN = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
PHONE_PATTERN = re.compile(r"\+?\d[\d\s().-]{7,}")


def region_bucket(lat: float, lng: float) -> str:
    mid_lat, mid_lng = 12.97, 77.59
    if lat is None or lng is None:
        return ""
    if lat < mid_lat - 0.03:
        return "South"
    if lat > mid_lat + 0.03:
        return "North"
    if lng < mid_lng - 0.04:
        return "West"
    if lng > mid_lng + 0.04:
        return "East"
    return "Central"


def nearby_search(location: str, page_token: Optional[str] = None) -> Dict[str, Any]:
    params = {
        "key": API_KEY,
        "location": location,
        "radius": SEARCH_RADIUS_METERS,
        "type": "school",
    }
    if page_token:
        params["pagetoken"] = page_token
    resp = SESSION.get(BASE_NEARBY_URL, params=params, timeout=20)
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") == "INVALID_REQUEST" and page_token:
        time.sleep(2)
        resp = SESSION.get(BASE_NEARBY_URL, params=params, timeout=20)
        resp.raise_for_status()
        data = resp.json()
    return data


def place_details(place_id: str) -> Dict[str, Any]:
    fields = [
        "name",
        "formatted_address",
        "formatted_phone_number",
        "geometry/location",
        "website",
        "business_status",
        "types",
    ]
    params = {
        "key": API_KEY,
        "place_id": place_id,
        "fields": ",".join(fields),
    }
    resp = SESSION.get(BASE_DETAILS_URL, params=params, timeout=20)
    resp.raise_for_status()
    return resp.json().get("result", {})


def extract_contact_from_url(url: str) -> Tuple[str, str]:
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


def collect_schools() -> List[Dict[str, Any]]:
    if not API_KEY:
        raise RuntimeError("GOOGLE_MAPS_API_KEY is not set")

    results: Dict[str, Dict[str, Any]] = {}

    for lat in GRID_LAT:
        for lng in GRID_LNG:
            loc = f"{lat},{lng}"
            page_token = None
            page_idx = 1
            while True:
                logging.info("Fetching page %s for center %s", page_idx, loc)
                data = nearby_search(loc, page_token)
                for item in data.get("results", []):
                    pid = item.get("place_id")
                    if not pid or pid in results:
                        continue
                    try:
                        detail = place_details(pid)
                    except requests.RequestException as exc:
                        logging.warning("Details failed for %s: %s", pid, exc)
                        continue
                    website = detail.get("website", "")
                    latlng = detail.get("geometry", {}).get("location", {})
                    lat_v = latlng.get("lat")
                    lng_v = latlng.get("lng")
                    results[pid] = {
                        "name": detail.get("name", ""),
                        "address": detail.get("formatted_address", ""),
                        "phone": detail.get("formatted_phone_number", ""),
                        "website": website,
                        "email": "",
                        "lat": lat_v,
                        "lng": lng_v,
                        "region": region_bucket(lat_v, lng_v),
                        "types": ",".join(detail.get("types", [])),
                        "business_status": detail.get("business_status", ""),
                        "place_id": pid,
                    }
                    time.sleep(0.3)

                page_token = data.get("next_page_token")
                if not page_token:
                    break
                time.sleep(2)
                page_idx += 1

    return list(results.values())


def enrich_contacts(rows: List[Dict[str, Any]], max_fetch: int = 300) -> None:
    count = 0
    for row in rows:
        if row.get("email") or not row.get("website"):
            continue
        if count >= max_fetch:
            break
        targets = build_targets(row["website"])
        for target in targets:
            if count >= max_fetch:
                break
            email, phone = extract_contact_from_url(target)
            count += 1
            if email:
                row["email"] = email
                break
            if phone and not row.get("phone"):
                row["phone"] = phone
            time.sleep(0.3)
    logging.info("Attempted %s contact fetches", count)


def write_excel(rows: List[Dict[str, Any]], path: str = OUTPUT_XLSX) -> None:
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
    rows = collect_schools()
    enrich_contacts(rows)
    write_excel(rows, OUTPUT_XLSX)


if __name__ == "__main__":
    main()
