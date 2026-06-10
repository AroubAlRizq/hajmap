# Hajj 1447 — Gulf Pilgrim Housing Price-Tier Analysis

Analyses Gulf-mission pilgrim housing contracts, tiers hotels into 3 price bands,
and tests the hypothesis that hotels closer to the Haram cost more.

## What it produces
- **Hajj_1447_Tier_Analysis.xlsx** — 3 sheets (one per tier). Each sheet shows:
  simple average and pilgrim-weighted average cost (SAR per pilgrim per night,
  incl. VAT), the % of each country's pilgrims that chose that tier, and a full
  contract detail table. All summary numbers are live Excel formulas.
- **tier_map.html** — interactive Leaflet map on a dark, minimal basemap. Each
  price tier is its own heatmap, toggled independently. Country toggles let you
  see where each Gulf country's pilgrims stay (dots coloured per country, with
  pilgrim-weighted average distance to the Haram shown). Insight buttons surface
  rankings and the price-vs-distance test. Hotel markers carry cost, mission,
  class, and distance on click.

## Run order
1. `APIFY_TOKEN=your_token python 01_geocode_hotels.py`
   Resolves each unique hotel's coordinates via the Apify Google Maps actor and
   writes `hotel_locations.json`. Uses `geocode_cache.json` so reruns never
   re-bill already-resolved hotels. Misses are logged — to retry one, set its
   value back to `null` in the cache and rerun.
2. `python 02_analyze.py`
   Filters Gulf pilgrims, tiers by price, computes distances, writes the Excel
   workbook and `map_data.json`.
3. Open `tier_map.html`. It fetches `map_data.json`, so serve from the same
   folder: `python -m http.server` then open http://localhost:8000/tier_map.html
   (opening the file directly may be blocked by browser fetch rules).

## Key decisions (edit at the top of the scripts)
- **Gulf = mission origin**, not hotel country. `country_name_en` is always Saudi
  Arabia (the hotel's location); the pilgrim's home country is `mission_name_en`.
  GCC set: Saudi Arabia, UAE, Kuwait, Qatar, Bahrain, Oman.
- **Cost metric**: `contract_value_inc_vat / pilgrims_count / contract_duration_days`
  = cost per pilgrim per night. This is the fair comparison across contracts of
  different size and length.
- **Tiers**: Tier 3 (Premium) = any hotel within 1km of the Haram, regardless of
  price. The remaining hotels (beyond 1km, or not geocoded) split by the median
  nightly cost: Tier 1 = cheaper half, Tier 2 = pricier half. Because Tier 3
  depends on distance, geocoding (step 1) must run before tiering. Star
  classification (`house_classification_en`) is carried as context, not used to
  tier. Change the radius via `PREMIUM_RADIUS_KM` at the top of `02_analyze.py`.
- **Distance**: haversine to Masjid al-Haram (21.4225 N, 39.8262 E).
- **File format**: scripts default to `.xlsx`; change `CONTRACTS_FILE` to your
  `.csv` if needed (loaders handle both).

## Dependencies
```
pip install pandas openpyxl requests
```
Leaflet and leaflet.heat load from CDN in the HTML — no install needed.

## Notes
- Hotels that don't geocode are excluded from the map but still counted in the
  Excel stats. Check the geocode step's "no match" log; messy Arabic-derived
  English names are the usual cause.
- Only the Apify token is required — distance is computed locally, so no other
  API key is needed.