"""
Step 4 — Nationality price-gap tables.

For each hotel, compares the Gulf-wide average cost per pilgrim per night with what
each Gulf nationality paid at that same hotel — so you can see who pays more for the
same room.

Produces Hajj_1447_Nationality_Gaps.xlsx with four sheets:
  1. All-Nationality Hotels  — only hotels used by ALL Gulf nationalities (full rows).
  2. Tier3 All Hotels        — every hotel within 1km of the Haram (gaps allowed).
  3. Outside Tier3 Hotels    — per-hotel comparison for hotels beyond 1km.
  4. Outside Tier3 by Nation — per-nationality avg pppn across their >1km hotels only.

Run AFTER 02_analyze.py (same inputs):  python 04_nationality_gaps.py
"""

import json
import math
import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# ---- config (identical to 02_analyze.py) ------------------------------------
CONTRACTS_FILE = "Hajj_1447 - Housing Contracts Query_20260609.xlsx"  # or .csv
LOCATIONS_FILE = "hotel_locations.json"
XLSX_OUT = "Hajj_1447_Nationality_Gaps.xlsx"

GCC = {"Saudi Arabia", "United Arab Emirates", "Kuwait", "Qatar", "Bahrain", "Oman"}
MISSION_COL = "mission_name_en"
HARAM_LAT, HARAM_LNG = 21.4225, 39.8262
PREMIUM_RADIUS_KM = 1.0
# -----------------------------------------------------------------------------


def load_contracts(path):
    if path.lower().endswith(".csv"):
        return pd.read_csv(path)
    return pd.read_excel(path)


def haversine_km(lat1, lng1, lat2, lng2):
    r = 6371.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi, dlmb = math.radians(lat2 - lat1), math.radians(lng2 - lng1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlmb / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def prepare(df, locations):
    for col in ["contract_value_inc_vat", "pilgrims_count", "contract_duration_days"]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df = df[df[MISSION_COL].str.strip().isin(GCC)].copy()
    df[MISSION_COL] = df[MISSION_COL].str.strip()
    df = df[(df["pilgrims_count"] > 0) & (df["contract_duration_days"] > 0)
            & (df["contract_value_inc_vat"] > 0)].copy()
    df["cost_pppn"] = (df["contract_value_inc_vat"]
                       / df["pilgrims_count"] / df["contract_duration_days"])

    def loc(name):
        rec = locations.get(str(name).strip())
        return (rec["lat"], rec["lng"]) if rec else (None, None)

    df["lat"], df["lng"] = zip(*df["hotel_name_en"].map(loc))
    df["dist_km"] = df.apply(
        lambda r: haversine_km(HARAM_LAT, HARAM_LNG, r["lat"], r["lng"])
        if pd.notna(r["lat"]) else None, axis=1)
    return df


# ---- styling ----------------------------------------------------------------
TITLE_FONT = Font(name="Arial", bold=True, size=14, color="1F3B73")
SUB_FONT = Font(name="Arial", size=9, italic=True, color="7A7A7A")
HEAD_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
GULF_HEAD_FILL = PatternFill("solid", start_color="1F3B73")
NAT_HEAD_FILL = PatternFill("solid", start_color="3C6098")
BASE = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def hotel_table(ws, title, sub, pivot, gulf_by_hotel, nations, dist_by_hotel=None):
    """Write a hotel-rows table: Gulf avg + per-nationality avg, colour-scaled."""
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = sub
    ws["A2"].font = SUB_FONT

    HDR = 4
    headers = ["Hotel"] + (["Dist (km)"] if dist_by_hotel is not None else []) \
        + ["Gulf average"] + list(nations)
    for j, h in enumerate(headers, 1):
        cell = ws.cell(HDR, j, h)
        cell.font = HEAD_FONT
        cell.fill = GULF_HEAD_FILL if h in ("Hotel", "Dist (km)", "Gulf average") \
            else NAT_HEAD_FILL
        cell.alignment = CENTER if j > 1 else LEFT
        cell.border = BORDER

    hotels = sorted(pivot.index, key=lambda x: gulf_by_hotel.get(x, 0), reverse=True)
    r = HDR + 1
    nat_first_col = 2 + (1 if dist_by_hotel is not None else 0) + 1  # first nationality col
    for h in hotels:
        c = 1
        ws.cell(r, c, h).font = BASE; ws.cell(r, c).border = BORDER; c += 1
        if dist_by_hotel is not None:
            d = dist_by_hotel.get(h)
            dc = ws.cell(r, c, round(float(d), 2) if pd.notna(d) else None)
            dc.font = BASE; dc.number_format = "#,##0.00"; dc.alignment = CENTER
            dc.border = BORDER; c += 1
        gv = gulf_by_hotel.get(h)
        gc = ws.cell(r, c, round(float(gv), 0) if pd.notna(gv) else None)
        gc.font = BOLD; gc.number_format = "#,##0"; gc.alignment = CENTER
        gc.border = BORDER; c += 1
        for nat in nations:
            v = pivot.loc[h, nat] if nat in pivot.columns else None
            nc = ws.cell(r, c, round(float(v), 0) if pd.notna(v) else None)
            nc.font = BASE; nc.number_format = "#,##0"; nc.alignment = CENTER
            nc.border = BORDER; c += 1
        r += 1
    last = r - 1

    # colour scale across the nationality columns (red = pays more, green = less)
    if last > HDR:
        first_col_letter = get_column_letter(nat_first_col)
        last_col_letter = get_column_letter(nat_first_col + len(nations) - 1)
        rng = f"{first_col_letter}{HDR+1}:{last_col_letter}{last}"
        ws.conditional_formatting.add(rng, ColorScaleRule(
            start_type="min", start_color="63BE7B",
            mid_type="percentile", mid_value=50, mid_color="FFEB84",
            end_type="max", end_color="F8696B"))

    ws.column_dimensions["A"].width = 34
    for j in range(2, len(headers) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 14
    ws.freeze_panes = ws.cell(HDR + 1, 2)
    return last


def build_hotel_pivot(sub):
    """hotel x nationality -> simple mean cost_pppn."""
    return sub.pivot_table(index="hotel_name_en", columns=MISSION_COL,
                           values="cost_pppn", aggfunc="mean")


def main():
    locations = {}
    if os.path.exists(LOCATIONS_FILE):
        with open(LOCATIONS_FILE, encoding="utf-8") as f:
            locations = json.load(f)
    else:
        print(f"WARNING: {LOCATIONS_FILE} missing — distance split degrades. "
              "Run 01_geocode_hotels.py first.")
    df = load_contracts(CONTRACTS_FILE)
    df = prepare(df, locations)
    if df.empty:
        raise SystemExit("No Gulf-mission contracts after filtering.")

    nations = sorted(df[MISSION_COL].unique())
    gulf_by_hotel = df.groupby("hotel_name_en")["cost_pppn"].mean()
    dist_by_hotel = df.groupby("hotel_name_en")["dist_km"].first()

    wb = Workbook()
    wb.remove(wb.active)

    # ---- Sheet 1: hotels serviced by ALL nationalities --------------------
    full_pivot = build_hotel_pivot(df)
    all_nat_mask = full_pivot[nations].notna().all(axis=1)
    s1 = full_pivot[all_nat_mask]
    ws1 = wb.create_sheet("All-Nationality Hotels")
    hotel_table(ws1, "Hotels serviced by all Gulf nationalities",
                "Simple avg cost per pilgrim/night (SAR, incl. VAT). "
                "Only hotels used by every Gulf nationality — fully comparable rows.",
                s1, gulf_by_hotel, nations)

    # ---- Sheet 2: ALL Tier-3 hotels (<=1km), gaps allowed -----------------
    t3 = df[df["dist_km"].notna() & (df["dist_km"] <= PREMIUM_RADIUS_KM)]
    s2 = build_hotel_pivot(t3)
    ws2 = wb.create_sheet("Tier3 All Hotels")
    hotel_table(ws2, f"Tier 3 — all hotels within {PREMIUM_RADIUS_KM}km of the Haram",
                "Every premium-range hotel, even if only some nationalities used it. "
                "Blank = that nationality had no contract there.",
                s2, gulf_by_hotel, nations, dist_by_hotel=dist_by_hotel)

    # ---- Sheet 3: hotels OUTSIDE Tier 3 (>1km) ----------------------------
    outside = df[df["dist_km"].isna() | (df["dist_km"] > PREMIUM_RADIUS_KM)]
    s3 = build_hotel_pivot(outside)
    ws3 = wb.create_sheet("Outside Tier3 Hotels")
    hotel_table(ws3, f"Hotels beyond {PREMIUM_RADIUS_KM}km of the Haram",
                "Per-hotel comparison for hotels outside the premium range "
                "(includes hotels without coordinates).",
                s3, gulf_by_hotel, nations, dist_by_hotel=dist_by_hotel)

    # ---- Sheet 4: by nationality, OUTSIDE Tier 3 only ---------------------
    ws4 = wb.create_sheet("Outside Tier3 by Nation")
    ws4["A1"] = f"Nationality averages — hotels beyond {PREMIUM_RADIUS_KM}km only"
    ws4["A1"].font = TITLE_FONT
    ws4["A2"] = ("Each nationality's simple avg cost per pilgrim/night across only "
                 "its hotels outside the premium range, vs the Gulf avg for that same set.")
    ws4["A2"].font = SUB_FONT
    HDR = 4
    for j, h in enumerate(["Nationality", "Avg cost (pppn)", "Hotels", "Pilgrims",
                           "Gulf avg (outside)", "Gap vs Gulf"], 1):
        cell = ws4.cell(HDR, j, h)
        cell.font = HEAD_FONT; cell.fill = GULF_HEAD_FILL
        cell.alignment = CENTER if j > 1 else LEFT; cell.border = BORDER
    gulf_outside = outside["cost_pppn"].mean()
    rows = []
    for nat in nations:
        g = outside[outside[MISSION_COL] == nat]
        if g.empty:
            continue
        rows.append((nat, g["cost_pppn"].mean(), g["hotel_name_en"].nunique(),
                     int(g["pilgrims_count"].sum())))
    rows.sort(key=lambda x: x[1], reverse=True)
    r = HDR + 1
    for nat, avg, nh, npil in rows:
        ws4.cell(r, 1, nat).font = BASE
        a = ws4.cell(r, 2, round(avg, 0)); a.font = BOLD; a.number_format = "#,##0"
        ws4.cell(r, 3, nh).font = BASE
        ws4.cell(r, 4, npil).font = BASE; ws4.cell(r, 4).number_format = "#,##0"
        gc = ws4.cell(r, 5, round(gulf_outside, 0)); gc.number_format = "#,##0"; gc.font = BASE
        gap = ws4.cell(r, 6, f"=B{r}-E{r}"); gap.number_format = "+#,##0;-#,##0"; gap.font = BASE
        for c in range(1, 7):
            ws4.cell(r, c).border = BORDER
            ws4.cell(r, c).alignment = CENTER if c > 1 else LEFT
        r += 1
    ws4.column_dimensions["A"].width = 22
    for col in "BCDEF":
        ws4.column_dimensions[col].width = 16

    wb.save(XLSX_OUT)
    print(f"Wrote {XLSX_OUT}")
    print(f"  All-nationality hotels: {len(s1)} | Tier3 hotels: {len(s2)} | "
          f"Outside hotels: {len(s3)} | nationalities outside: {len(rows)}")


if __name__ == "__main__":
    main()