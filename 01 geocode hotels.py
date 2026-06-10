"""
Step 1 — Geocode hotels via Apify (Google Maps scraper), with a persistent cache.

Reads unique hotel names from the contracts file, looks up lat/lng for each via
the Apify Google Maps actor, and writes hotel_locations.json.

Run locally:  APIFY_TOKEN=your_token  python 01_geocode_hotels.py
Reruns are cheap: anything already in the cache is skipped (never re-billed).
"""

import os
import json
import time
import pandas as pd
import requests

# ---- config ----------------------------------------------------------------
CONTRACTS_FILE = "Hajj_1447 - Housing Contracts Query_20260609.xlsx"  # or .csv
HOTEL_NAME_COL = "hotel_name_en"

# Only geocode hotels used by Gulf-mission pilgrims (the study population).
# Pilgrim origin lives in mission_name_en, NOT country_name_en (= hotel country).
MISSION_COL = "mission_name_en"
GCC = {"Saudi Arabia", "United Arab Emirates", "Kuwait", "Qatar", "Bahrain", "Oman"}
CITY_HINT = "Makkah, Saudi Arabia"
CACHE_FILE = "geocode_cache.json"          # persists across runs — do not delete
OUTPUT_FILE = "hotel_locations.json"

APIFY_TOKEN = os.environ.get("APIFY_TOKEN")
# Google Maps scraper actor. nwua9Gu5YrADL7ZDj = "compass/crawler-google-places"
APIFY_ACTOR = "nwua9Gu5YrADL7ZDj"
APIFY_ENDPOINT = (
    f"https://api.apify.com/v2/acts/{APIFY_ACTOR}"
    f"/run-sync-get-dataset-items?token={{token}}"
)
# -----------------------------------------------------------------------------


def load_contracts(path):
    if path.lower().endswith(".csv"):
        return pd.read_csv(path, dtype=str)
    return pd.read_excel(path, dtype=str)


def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=2)


def geocode_one(hotel_name):
    """Query Apify Google Maps actor for a single hotel; return (lat, lng) or None."""
    payload = {
        "searchStringsArray": [f"{hotel_name}, {CITY_HINT}"],
        "maxCrawledPlacesPerSearch": 1,
        "language": "en",
        "skipClosedPlaces": False,
    }
    url = APIFY_ENDPOINT.format(token=APIFY_TOKEN)
    resp = requests.post(url, json=payload, timeout=180)
    resp.raise_for_status()
    items = resp.json()
    if not items:
        return None
    loc = items[0].get("location") or {}
    lat, lng = loc.get("lat"), loc.get("lng")
    if lat is None or lng is None:
        return None
    return {
        "lat": float(lat),
        "lng": float(lng),
        "matched_name": items[0].get("title", ""),
        "address": items[0].get("address", ""),
    }


def main():
    if not APIFY_TOKEN:
        raise SystemExit("Set APIFY_TOKEN in your environment before running.")

    df = load_contracts(CONTRACTS_FILE)
    before = len(df)
    df = df[df[MISSION_COL].str.strip().isin(GCC)]
    print(f"Filtered to Gulf-mission contracts: {len(df)} of {before} rows.")
    hotels = sorted({h.strip() for h in df[HOTEL_NAME_COL].dropna() if h.strip()})
    print(f"{len(hotels)} unique Gulf-pilgrim hotels to resolve.")

    cache = load_cache()
    resolved, missed = 0, 0

    for i, hotel in enumerate(hotels, 1):
        if hotel in cache:
            continue
        try:
            result = geocode_one(hotel)
        except Exception as e:                      # noqa: BLE001
            print(f"  [{i}] ERROR {hotel!r}: {e}")
            result = None
        cache[hotel] = result                       # cache misses too (as null)
        if result:
            resolved += 1
        else:
            missed += 1
            print(f"  [{i}] no match: {hotel!r}")
        if i % 10 == 0:
            save_cache(cache)                        # checkpoint
            print(f"  ...{i}/{len(hotels)} processed")
        time.sleep(0.3)                              # be polite

    save_cache(cache)

    # Emit only successfully located hotels for the downstream steps.
    located = {k: v for k, v in cache.items() if v}
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(located, f, ensure_ascii=False, indent=2)

    print(f"\nDone. Newly resolved: {resolved}, missed: {missed}.")
    print(f"Total located hotels: {len(located)} -> {OUTPUT_FILE}")
    if missed:
        print("Tip: missed hotels often need a cleaned name. Re-run after editing "
              "geocode_cache.json (set their value back to null to retry).")


if __name__ == "__main__":
    main()