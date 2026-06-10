"""
Step 3 — Build a PowerPoint-chart-ready workbook.

Produces one workbook (Hajj_1447_Chart_Sheets.xlsx) with three sheet groups,
each sheet laid out as a clean block you can select and drop into a PPT
clustered-bar chart (mirrors the Ministry slide: one bar for the country/segment,
one bar for the Gulf average, per hotel).

Sheets:
  Country sheets  — one per Gulf country: each hotel that country uses, with the
                    country's simple-avg cost vs the Gulf simple-avg cost at that
                    hotel. Overall country average shown as a reference value.
  Star sheets     — one per star classification (1..5 Stars etc.): each hotel in
                    that class, segment avg vs Gulf avg.
  Tier sheets     — one per price tier: each hotel in that tier, tier avg vs Gulf avg.

Run AFTER 02_analyze.py (needs the same inputs):  python 03_chart_sheets.py
"""

import json
import math
import os
import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, Series

# ---- config (kept identical to 02_analyze.py) -------------------------------
CONTRACTS_FILE = "Hajj_1447 - Housing Contracts Query_20260609.xlsx"  # or .csv
LOCATIONS_FILE = "hotel_locations.json"
XLSX_OUT = "Hajj_1447_Chart_Sheets.xlsx"

GCC = {"Saudi Arabia", "United Arab Emirates", "Kuwait", "Qatar", "Bahrain", "Oman"}
MISSION_COL = "mission_name_en"
HARAM_LAT, HARAM_LNG = 21.4225, 39.8262
PREMIUM_RADIUS_KM = 1.0
TIER_LABELS = {1: "Tier 1 - Budget", 2: "Tier 2 - Mid",
               3: "Tier 3 - Premium (<1km Haram)"}

# Slide palette (matches the Ministry deck: light steel-blue + deep navy)
SEG_FILL = "8FB4CE"      # segment bars (light blue)
GULF_FILL = "1F3B73"     # Gulf-average bars (deep navy)
ACCENT = "C8A24B"        # gold rule/title accent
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

    within = df["dist_km"].notna() & (df["dist_km"] <= PREMIUM_RADIUS_KM)
    df["tier"] = 0
    df.loc[within, "tier"] = 3
    rest = df[~within]
    if not rest.empty:
        med = rest["cost_pppn"].median()
        df.loc[(~within) & (df["cost_pppn"] <= med), "tier"] = 1
        df.loc[(~within) & (df["cost_pppn"] > med), "tier"] = 2
    df["tier"] = df["tier"].astype(int)
    return df


# ---- styling helpers --------------------------------------------------------
TITLE_FONT = Font(name="Arial", bold=True, size=15, color="1F3B73")
SUB_FONT = Font(name="Arial", size=10, italic=True, color="7A7A7A")
HEAD_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
HEAD_FILL = PatternFill("solid", start_color="1F3B73")
BASE = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
NOTE_FONT = Font(name="Arial", size=10, bold=True, color="1F3B73")
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def safe_title(name):
    # Excel sheet titles: max 31 chars, no : \ / ? * [ ]
    name = re.sub(r'[:\\/?*\[\]]', "-", str(name))
    return name[:31]


def gulf_hotel_avg(df):
    """Gulf-wide simple average cost per hotel (the comparison baseline)."""
    return df.groupby("hotel_name_en")["cost_pppn"].mean()


def write_chart_sheet(wb, sheet_name, title, sub, seg_label,
                      seg_series, gulf_series, overall_avg, seg_color=SEG_FILL):
    """One sheet = a chart-ready block + an embedded clustered bar chart.
    seg_series / gulf_series: dict {hotel_name: value}. Sorted by segment value desc."""
    ws = wb.create_sheet(title=safe_title(sheet_name))

    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = sub
    ws["A2"].font = SUB_FONT

    # header row of the data block
    HDR = 4
    ws.cell(HDR, 1, "Hotel").font = HEAD_FONT
    ws.cell(HDR, 2, seg_label).font = HEAD_FONT
    ws.cell(HDR, 3, "Gulf average").font = HEAD_FONT
    for c in range(1, 4):
        cell = ws.cell(HDR, c)
        cell.fill = HEAD_FILL
        cell.alignment = CENTER if c > 1 else LEFT
        cell.border = BORDER

    # rows, sorted by segment cost desc (matches slide's tall→short feel)
    hotels = sorted(seg_series.keys(), key=lambda h: seg_series[h], reverse=True)
    r = HDR + 1
    for h in hotels:
        ws.cell(r, 1, h).font = BASE
        v = ws.cell(r, 2, round(float(seg_series[h]), 0)); v.font = BASE
        v.number_format = "#,##0"; v.alignment = CENTER
        g = gulf_series.get(h)
        gc = ws.cell(r, 3, round(float(g), 0) if pd.notna(g) else None)
        gc.font = BASE; gc.number_format = "#,##0"; gc.alignment = CENTER
        for c in range(1, 4):
            ws.cell(r, c).border = BORDER
        r += 1
    last = r - 1
    n = last - HDR

    # overall average note (the slide's "Average: 658")
    ws.cell(HDR, 5, f"{seg_label} overall avg").font = NOTE_FONT
    avgcell = ws.cell(HDR + 1, 5, round(float(overall_avg), 0))
    avgcell.font = Font(name="Arial", bold=True, size=20, color="1F3B73")
    avgcell.number_format = "#,##0"
    ws.cell(HDR + 2, 5, "SAR / pilgrim / night").font = SUB_FONT

    # widths
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["E"].width = 22

    if n >= 1:
        chart = BarChart()
        chart.type = "col"
        chart.grouping = "clustered"
        chart.title = title
        chart.y_axis.title = "SAR / pilgrim / night"
        chart.x_axis.title = None
        chart.height = 9
        chart.width = max(18, min(40, n * 1.5))
        data = Reference(ws, min_col=2, max_col=3, min_row=HDR, max_row=last)
        cats = Reference(ws, min_col=1, min_row=HDR + 1, max_row=last)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        # colour the two series to match the slide
        chart.series[0].graphicalProperties.solidFill = seg_color
        chart.series[1].graphicalProperties.solidFill = GULF_FILL
        chart.gapWidth = 60
        ws.add_chart(chart, f"G{HDR}")
    return ws


def build(df):
    wb = Workbook()
    wb.remove(wb.active)

    gulf_avg = gulf_hotel_avg(df)                 # baseline per hotel
    overall_gulf = df["cost_pppn"].mean()

    # index / contents sheet
    idx = wb.create_sheet("Index")
    idx["A1"] = "Hajj 1447 — Gulf Pilgrim Housing: Chart Sheets"
    idx["A1"].font = TITLE_FONT
    idx["A2"] = ("Each sheet is a ready-to-chart block (Hotel | segment | Gulf average) "
                 "with an embedded clustered-bar chart. Costs are simple averages, "
                 "SAR per pilgrim per night incl. VAT.")
    idx["A2"].font = SUB_FONT
    idx["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    idx.merge_cells("A2:F4")
    idx.column_dimensions["A"].width = 30
    contents_row = 6
    idx.cell(contents_row, 1, "Sheet").font = HEAD_FONT
    idx.cell(contents_row, 2, "What it shows").font = HEAD_FONT
    for c in (1, 2):
        idx.cell(contents_row, c).fill = HEAD_FILL
    cr = contents_row + 1

    def log(name, desc):
        nonlocal cr
        idx.cell(cr, 1, name).font = BASE
        idx.cell(cr, 2, desc).font = BASE
        cr += 1

    # ---- country sheets ----
    for country in sorted(df[MISSION_COL].str.strip().unique()):
        sub = df[df[MISSION_COL].str.strip() == country]
        seg = sub.groupby("hotel_name_en")["cost_pppn"].mean().to_dict()
        if not seg:
            continue
        nm = safe_title(country)
        write_chart_sheet(
            wb, nm,
            f"Detailed housing-price analysis — {country} pilgrims",
            "Hotel prices in Makkah: this country vs Gulf average",
            country, seg, gulf_avg, sub["cost_pppn"].mean())
        log(nm, f"{country}: per-hotel cost vs Gulf average")

    # ---- star-category sheets ----
    if "house_classification_en" in df.columns:
        for star in sorted(df["house_classification_en"].dropna().unique()):
            sub = df[df["house_classification_en"] == star]
            seg = sub.groupby("hotel_name_en")["cost_pppn"].mean().to_dict()
            if not seg:
                continue
            nm = safe_title(f"Star - {star}")
            write_chart_sheet(
                wb, nm,
                f"Housing-price analysis — {star} hotels",
                "Per-hotel cost in this star class vs Gulf average",
                str(star), seg, gulf_avg, sub["cost_pppn"].mean(),
                seg_color=ACCENT)
            log(nm, f"{star}: per-hotel cost vs Gulf average")

    # ---- tier sheets ----
    for tier in (1, 2, 3):
        sub = df[df["tier"] == tier]
        seg = sub.groupby("hotel_name_en")["cost_pppn"].mean().to_dict()
        if not seg:
            continue
        nm = safe_title(TIER_LABELS[tier].split(" - ")[0])
        write_chart_sheet(
            wb, nm,
            f"Housing-price analysis — {TIER_LABELS[tier]}",
            "Per-hotel cost in this tier vs Gulf average",
            TIER_LABELS[tier].split(" - ")[0], seg, gulf_avg,
            sub["cost_pppn"].mean())
        log(nm, f"{TIER_LABELS[tier]}: per-hotel cost vs Gulf average")

    idx.cell(cr + 1, 1, "Gulf overall average (SAR pppn):").font = BOLD
    oc = idx.cell(cr + 1, 2, round(float(overall_gulf), 0))
    oc.font = BOLD; oc.number_format = "#,##0"

    wb.save(XLSX_OUT)


def main():
    locations = {}
    if os.path.exists(LOCATIONS_FILE):
        with open(LOCATIONS_FILE, encoding="utf-8") as f:
            locations = json.load(f)
    else:
        print(f"WARNING: {LOCATIONS_FILE} missing — distances/tiers degrade. "
              "Run 01_geocode_hotels.py first.")
    df = load_contracts(CONTRACTS_FILE)
    df = prepare(df, locations)
    if df.empty:
        raise SystemExit("No Gulf-mission contracts after filtering.")
    build(df)
    print(f"Wrote {XLSX_OUT} — "
          f"{df[MISSION_COL].str.strip().nunique()} country sheets, "
          f"{df['house_classification_en'].nunique()} star sheets, "
          f"{df['tier'].nunique()} tier sheets (+ Index).")


if __name__ == "__main__":
    main()