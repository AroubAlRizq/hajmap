"""
Step 2 — Analyse Gulf-pilgrim contracts, tier by price, and emit outputs.

Inputs:
  - contracts file (xlsx/csv)
  - hotel_locations.json  (from 01_geocode_hotels.py)

Outputs:
  - Hajj_1447_Tier_Analysis.xlsx   (3 sheets, one per tier)
  - map_data.json                  (consumed by the Leaflet map)

Run:  python 02_analyze.py
"""

import json
import math
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---- config ----------------------------------------------------------------
CONTRACTS_FILE = "Hajj_1447 - Housing Contracts Query_20260609.xlsx"  # or .csv
LOCATIONS_FILE = "hotel_locations.json"
XLSX_OUT = "Hajj_1447_Tier_Analysis.xlsx"
MAP_JSON_OUT = "map_data.json"

# Pilgrim origin lives in the mission columns, not country_name_en (= hotel country).
GCC = {"Saudi Arabia", "United Arab Emirates", "Kuwait", "Qatar", "Bahrain", "Oman"}
MISSION_COL = "mission_name_en"

# Grand Mosque (Masjid al-Haram) reference point.
HARAM_LAT, HARAM_LNG = 21.4225, 39.8262

# Tier 3 is now defined by proximity, not price: any hotel within this radius.
PREMIUM_RADIUS_KM = 1.0

TIER_LABELS = {1: "Tier 1 - Budget", 2: "Tier 2 - Mid",
               3: "Tier 3 - Premium (<1km Haram)"}
# -----------------------------------------------------------------------------


def load_contracts(path):
    if path.lower().endswith(".csv"):
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path)
    return df


def haversine_km(lat1, lng1, lat2, lng2):
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlmb = math.radians(lng2 - lng1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlmb / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def prepare(df):
    # numeric coercion
    for col in ["contract_value", "contract_value_inc_vat",
                "pilgrims_count", "contract_duration_days"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # filter Gulf pilgrims by mission origin
    df = df[df[MISSION_COL].str.strip().isin(GCC)].copy()

    # drop rows that can't yield a valid per-pilgrim-per-night cost
    df = df[(df["pilgrims_count"] > 0) &
            (df["contract_duration_days"] > 0) &
            (df["contract_value_inc_vat"] > 0)].copy()

    # core metric: cost per pilgrim per night (incl. VAT)
    df["cost_pppn"] = (df["contract_value_inc_vat"]
                       / df["pilgrims_count"]
                       / df["contract_duration_days"])
    return df


def assign_tiers(df):
    """Tier 3 = within PREMIUM_RADIUS_KM of the Haram (any price).
    Everything beyond (or without coords) splits by price median: T1 cheaper, T2 pricier."""
    within = df["dist_haram_km"].notna() & (df["dist_haram_km"] <= PREMIUM_RADIUS_KM)

    n_nocoord = df["dist_haram_km"].isna().sum()
    if n_nocoord:
        print(f"NOTE: {n_nocoord} contracts have no coordinates and cannot be tested "
              f"against the {PREMIUM_RADIUS_KM}km rule — they are split by price into T1/T2.")

    df["tier"] = 0
    df.loc[within, "tier"] = 3

    rest = df[~within]
    if not rest.empty:
        median = rest["cost_pppn"].median()
        df.loc[(~within) & (df["cost_pppn"] <= median), "tier"] = 1
        df.loc[(~within) & (df["cost_pppn"] > median), "tier"] = 2

    df["tier"] = df["tier"].astype(int)
    return df


def attach_locations(df, locations):
    def lookup(name):
        rec = locations.get(str(name).strip())
        if rec:
            return pd.Series([rec["lat"], rec["lng"]])
        return pd.Series([None, None])

    df[["lat", "lng"]] = df["hotel_name_en"].apply(lookup)
    df["dist_haram_km"] = df.apply(
        lambda r: haversine_km(HARAM_LAT, HARAM_LNG, r["lat"], r["lng"])
        if pd.notna(r["lat"]) else None, axis=1)
    return df


# ---- Excel ------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", start_color="1F4E78")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Arial", bold=True, size=14, color="1F4E78")
BASE_FONT = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header_row(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def write_tier_sheet(ws, tier, df_all):
    """One sheet per tier: summary stats + per-country share + hotel detail."""
    sub = df_all[df_all["tier"] == tier]
    total_pilgrims_all = df_all["pilgrims_count"].sum()

    ws["A1"] = TIER_LABELS[tier]
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Cost = SAR per pilgrim per night, incl. VAT. Gulf-mission pilgrims only."
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="808080")

    # --- summary block (formulas reference the detail table below) ----------
    # We place the detail table first conceptually but write summary at top using
    # absolute references into the detail rows, so the workbook stays dynamic.
    # Detail table starts at DETAIL_HDR row.
    DETAIL_HDR = 16
    detail_cols = ["contract_no", "mission_name_en", "hotel_name_en",
                   "house_classification_en", "district",
                   "pilgrims_count", "contract_duration_days",
                   "contract_value_inc_vat", "cost_pppn",
                   "lat", "lng", "dist_haram_km"]
    nrows = len(sub)
    first = DETAIL_HDR + 1
    last = DETAIL_HDR + nrows
    cost_rng = f"I{first}:I{last}"        # cost_pppn is the 9th detail col -> I
    pil_rng = f"F{first}:F{last}"         # pilgrims_count -> F
    dist_rng = f"L{first}:L{last}"        # dist_haram_km -> L

    ws["A4"] = "Summary"
    ws["A4"].font = BOLD
    summary = [
        ("Contracts in tier", f"=COUNT({cost_rng})"),
        ("Pilgrims in tier", f"=SUM({pil_rng})"),
        ("Simple avg cost (SAR pppn)", f"=AVERAGE({cost_rng})"),
        ("Pilgrim-weighted avg cost (SAR pppn)",
         f"=SUMPRODUCT({cost_rng},{pil_rng})/SUM({pil_rng})"),
        ("Min cost (SAR pppn)", f"=MIN({cost_rng})"),
        ("Max cost (SAR pppn)", f"=MAX({cost_rng})"),
        ("Avg distance to Haram (km)", f"=AVERAGE({dist_rng})"),
    ]
    r = 5
    for label, formula in summary:
        ws.cell(row=r, column=1, value=label).font = BASE_FONT
        c = ws.cell(row=r, column=2, value=formula)
        c.font = BASE_FONT
        if "cost" in label.lower():
            c.number_format = "#,##0.0"
        elif "distance" in label.lower():
            c.number_format = "#,##0.00"
        else:
            c.number_format = "#,##0"
        r += 1

    # --- per-country share of THIS tier vs that country's total -------------
    # % of each country's pilgrims that chose this tier.
    ws["D4"] = "Country share of tier"
    ws["D4"].font = BOLD
    ws.cell(row=5, column=4, value="Country").font = HEADER_FONT
    ws.cell(row=5, column=5, value="Pilgrims (tier)").font = HEADER_FONT
    ws.cell(row=5, column=6, value="% of country's pilgrims").font = HEADER_FONT
    for cc in (4, 5, 6):
        cell = ws.cell(row=5, column=cc)
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER

    country_tier = (sub.groupby("mission_name_en")["pilgrims_count"]
                       .sum())
    country_total = (df_all.groupby("mission_name_en")["pilgrims_count"]
                          .sum())
    rr = 6
    for country in sorted(country_total.index):
        in_tier = float(country_tier.get(country, 0))
        tot = float(country_total.get(country, 0))
        ws.cell(row=rr, column=4, value=country).font = BASE_FONT
        ws.cell(row=rr, column=5, value=in_tier).font = BASE_FONT
        pct = ws.cell(row=rr, column=6,
                      value=(in_tier / tot) if tot else 0)
        pct.number_format = "0.0%"
        pct.font = BASE_FONT
        rr += 1

    # --- detail table -------------------------------------------------------
    headers = ["Contract", "Mission", "Hotel", "Class", "District",
               "Pilgrims", "Nights", "Value inc VAT", "Cost pppn",
               "Lat", "Lng", "Dist Haram (km)"]
    for j, h in enumerate(headers, 1):
        ws.cell(row=DETAIL_HDR, column=j, value=h)
    style_header_row(ws, DETAIL_HDR, len(headers))

    for i, (_, row) in enumerate(sub.iterrows()):
        ridx = first + i
        vals = [row["contract_no"], row["mission_name_en"], row["hotel_name_en"],
                row.get("house_classification_en", ""), row.get("district", ""),
                row["pilgrims_count"], row["contract_duration_days"],
                row["contract_value_inc_vat"], row["cost_pppn"],
                row["lat"], row["lng"], row["dist_haram_km"]]
        for j, v in enumerate(vals, 1):
            cell = ws.cell(row=ridx, column=j,
                           value=(None if (isinstance(v, float) and pd.isna(v)) else v))
            cell.font = BASE_FONT
            cell.border = BORDER
            if j in (8,):
                cell.number_format = "#,##0"
            elif j == 9:
                cell.number_format = "#,##0.0"
            elif j == 12:
                cell.number_format = "#,##0.00"

    widths = [12, 16, 30, 10, 14, 10, 8, 16, 12, 11, 11, 14]
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w


def build_excel(df):
    wb = Workbook()
    wb.remove(wb.active)
    for tier in (1, 2, 3):
        ws = wb.create_sheet(title=TIER_LABELS[tier].split(" - ")[0])
        write_tier_sheet(ws, tier, df)
    wb.save(XLSX_OUT)


# ---- map data ---------------------------------------------------------------
def build_map_json(df):
    located = df[df["lat"].notna()].copy()
    points = []
    for _, r in located.iterrows():
        points.append({
            "tier": int(r["tier"]),
            "hotel": r["hotel_name_en"],
            "mission": r["mission_name_en"],
            "lat": round(float(r["lat"]), 6),
            "lng": round(float(r["lng"]), 6),
            "cost_pppn": round(float(r["cost_pppn"]), 2),
            "pilgrims": int(r["pilgrims_count"]),
            "class": r.get("house_classification_en", ""),
            "dist_km": round(float(r["dist_haram_km"]), 3),
        })
    # Per-country rollup for the country toggles and "proximity preference" insight.
    country_stats = {}
    for country, g in located.groupby("mission_name_en"):
        pilg = g["pilgrims_count"]
        country_stats[country] = {
            "hotels": int(len(g)),
            "pilgrims": int(pilg.sum()),
            # pilgrim-weighted mean distance: how close this country tends to stay
            "wavg_dist_km": round(float((g["dist_haram_km"] * pilg).sum() / pilg.sum()), 3),
            "avg_cost_pppn": round(float((g["cost_pppn"] * pilg).sum() / pilg.sum()), 2),
            "tier_pilgrims": {str(t): int(g[g["tier"] == t]["pilgrims_count"].sum())
                              for t in (1, 2, 3)},
        }

    # Per-star rollup for the star-classification toggles.
    star_stats = {}
    for star, g in located.groupby("house_classification_en"):
        if not str(star).strip():
            continue
        pilg = g["pilgrims_count"]
        star_stats[str(star).strip()] = {
            "hotels": int(len(g)),
            "pilgrims": int(pilg.sum()),
            "avg_cost_pppn": round(float((g["cost_pppn"] * pilg).sum() / pilg.sum()), 2),
            "wavg_dist_km": round(float((g["dist_haram_km"] * pilg).sum() / pilg.sum()), 3),
        }

    out = {
        "haram": {"lat": HARAM_LAT, "lng": HARAM_LNG},
        "premium_radius_km": PREMIUM_RADIUS_KM,
        "tier_labels": {str(k): v for k, v in TIER_LABELS.items()},
        "country_stats": country_stats,
        "star_stats": star_stats,
        "points": points,
    }
    with open(MAP_JSON_OUT, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, indent=2)


def main():
    df = load_contracts(CONTRACTS_FILE)
    df = prepare(df)
    if df.empty:
        raise SystemExit("No Gulf-mission contracts found after filtering.")

    locations = {}
    if os.path.exists(LOCATIONS_FILE):
        with open(LOCATIONS_FILE, encoding="utf-8") as f:
            locations = json.load(f)
    else:
        print(f"WARNING: {LOCATIONS_FILE} not found — distances unavailable, so the "
              "<1km premium rule can't apply. Run 01_geocode_hotels.py first.")
    df = attach_locations(df, locations)

    # tiering depends on distance, so it must run AFTER locations are attached
    df = assign_tiers(df)

    build_excel(df)
    build_map_json(df)

    located = df["lat"].notna().sum()
    print(f"Gulf contracts analysed: {len(df)} | hotels located: {located}")
    print(f"Wrote {XLSX_OUT} and {MAP_JSON_OUT}")


if __name__ == "__main__":
    main()