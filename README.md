# Bangalore Schools Collector

This tool collects Bangalore schools using the Google Places API (compliant with Google Terms) and outputs a CSV. Emails are not provided by Places; the script attempts to fetch each school's website (when present) and extract a `mailto:` link.

## Prerequisites
- Python 3.9+
- Google Maps Platform API key with Places API enabled
- Environment variable `GOOGLE_MAPS_API_KEY` set to your key

## Install
```
python -m pip install -r requirements.txt
```

## Run
```
set GOOGLE_MAPS_API_KEY=YOUR_KEY_HERE
python places_scraper.py
```
Output: `bangalore_schools.csv` in the project root.

## Notes
- The search uses a 50km radius around central Bangalore and `type=school`.
- API does not provide email; website scraping is best-effort and may be incomplete.
- Respect API quotas and billing; the script spaces requests modestly but adjust sleeps if you hit rate limits.

## No-key alternative (OpenStreetMap/Overpass)
- Uses open OSM data via Overpass (no API key) to pull schools in a Bangalore bounding box.
- File: `osm_school_scraper.py`
- Output: `bangalore_schools_osm.xlsx`

Run:
```
python osm_school_scraper.py
```
Notes: Overpass is rate-limited; if one endpoint throttles, the script tries a fallback. Emails are rarely present in OSM; when a website exists, the script makes a best-effort attempt to extract a `mailto:` link (capped requests for politeness).
