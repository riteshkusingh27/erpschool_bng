"""Extract phone numbers and build WhatsApp links from bangalore_schools_places.xlsx.

Input: bangalore_schools_places.xlsx (from Places scraper)
Output: schools_phone_whatsapp.xlsx

Logic:
- Reads the first sheet, uses the header row to map columns (expects 'name' and 'phone').
- Cleans phone numbers to a digit-only string for WhatsApp links; keeps the raw phone too.
- If multiple numbers are present, takes the first plausible one.
"""

import re
from pathlib import Path
from typing import Dict, List, Tuple

from openpyxl import load_workbook, Workbook

INPUT = Path("bangalore_schools_places.xlsx")
OUTPUT = Path("schools_phone_whatsapp.xlsx")

PHONE_TOKEN = re.compile(r"\+?[\d\s().-]{7,}")
DIGITS = re.compile(r"\D")


def pick_phone(raw: str) -> Tuple[str, str]:
    if not raw:
        return "", ""
    # Take the first token that looks like a phone chunk
    match = PHONE_TOKEN.search(raw)
    if not match:
        return raw.strip(), ""
    token = match.group(0)
    digits = DIGITS.sub("", token)
    # Remove leading zeros if very long
    digits = digits.lstrip("0") if len(digits) > 10 else digits
    if len(digits) < 10:
        return raw.strip(), ""
    wa = f"https://wa.me/{digits}"
    return token.strip(), wa


def load_rows(path: Path) -> List[Dict[str, str]]:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    wb = load_workbook(path)
    ws = wb.active
    headers = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    rows: List[Dict[str, str]] = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        rec: Dict[str, str] = {}
        for h, v in zip(headers, row):
            rec[h] = v if v is not None else ""
        rows.append(rec)
    return rows


def write_rows(rows: List[Dict[str, str]], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "phones"
    headers = [
        "name",
        "phone_raw",
        "whatsapp_link",
        "website",
        "email",
        "address",
        "region",
        "place_id",
    ]
    ws.append(headers)
    for rec in rows:
        ws.append([
            rec.get("name", ""),
            rec.get("phone_raw", ""),
            rec.get("whatsapp_link", ""),
            rec.get("website", ""),
            rec.get("email", ""),
            rec.get("address", ""),
            rec.get("region", ""),
            rec.get("place_id", ""),
        ])
    wb.save(path)


def main():
    input_rows = load_rows(INPUT)
    out_rows: List[Dict[str, str]] = []
    for rec in input_rows:
        raw_phone = str(rec.get("phone", "") or "").strip()
        phone_raw, wa = pick_phone(raw_phone)
        out_rows.append(
            {
                "name": rec.get("name", ""),
                "phone_raw": phone_raw,
                "whatsapp_link": wa,
                "website": rec.get("website", ""),
                "email": rec.get("email", ""),
                "address": rec.get("address", ""),
                "region": rec.get("region", ""),
                "place_id": rec.get("place_id", ""),
            }
        )
    write_rows(out_rows, OUTPUT)


if __name__ == "__main__":
    main()
