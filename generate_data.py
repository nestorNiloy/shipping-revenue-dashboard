"""
Shipping Revenue Management — Data Generator
=============================================
Generates a realistic 12-month container shipping dataset and writes it
to a structured Excel workbook with four sheets:

  1. Revenue_Records   — one row per trade lane / week / product
  2. Campaign_Tracker  — commercial campaigns with KPI targets vs actuals
  3. KPI_Snapshots     — monthly rolled-up KPIs for the Power BI model
  4. Data_Quality_Log  — intentional quality issues for demonstration

Run:
    python generate_data.py
Output:
    hapag_lloyd_revenue_data.xlsx
"""

import random
from datetime import date, timedelta

import numpy as np
import pandas as pd
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ── reproducibility ──────────────────────────────────────────────────────────
random.seed(42)
np.random.seed(42)

# ── domain constants ─────────────────────────────────────────────────────────
TRADE_LANES = [
    "Asia – North Europe",
    "Asia – Mediterranean",
    "Transatlantic Eastbound",
    "Transatlantic Westbound",
    "Asia – North America West Coast",
    "Asia – North America East Coast",
    "Middle East – Europe",
    "Intra-Asia",
]

LANE_ORIGINS = {
    "Asia – North Europe":              ["Shanghai", "Ningbo", "Busan", "Singapore"],
    "Asia – Mediterranean":             ["Shanghai", "Ningbo", "Guangzhou", "Kaohsiung"],
    "Transatlantic Eastbound":          ["New York", "Baltimore", "Charleston", "Savannah"],
    "Transatlantic Westbound":          ["Hamburg", "Rotterdam", "Antwerp", "Felixstowe"],
    "Asia – North America West Coast":  ["Shanghai", "Yantian", "Busan", "Tokyo"],
    "Asia – North America East Coast":  ["Shanghai", "Ningbo", "Singapore", "Colombo"],
    "Middle East – Europe":             ["Jebel Ali", "Dammam", "Aqaba", "Salalah"],
    "Intra-Asia":                       ["Singapore", "Busan", "Kaohsiung", "Hong Kong"],
}

LANE_DESTINATIONS = {
    "Asia – North Europe":              ["Hamburg", "Rotterdam", "Antwerp", "Felixstowe"],
    "Asia – Mediterranean":             ["Barcelona", "Valencia", "Genoa", "Piraeus"],
    "Transatlantic Eastbound":          ["Hamburg", "Rotterdam", "Antwerp", "Le Havre"],
    "Transatlantic Westbound":          ["New York", "Baltimore", "Norfolk", "Charleston"],
    "Asia – North America West Coast":  ["Los Angeles", "Long Beach", "Seattle", "Vancouver"],
    "Asia – North America East Coast":  ["New York", "Savannah", "Houston", "Miami"],
    "Middle East – Europe":             ["Hamburg", "Rotterdam", "Felixstowe", "Antwerp"],
    "Intra-Asia":                       ["Shanghai", "Ningbo", "Tokyo", "Manila"],
}

MARKETS = {
    "Asia – North Europe":              "Far East",
    "Asia – Mediterranean":             "Far East",
    "Transatlantic Eastbound":          "Americas",
    "Transatlantic Westbound":          "Americas",
    "Asia – North America West Coast":  "Far East",
    "Asia – North America East Coast":  "Far East",
    "Middle East – Europe":             "Middle East",
    "Intra-Asia":                       "Far East",
}

PRODUCTS       = ["FCL Standard", "FCL Premium", "LCL", "Reefer", "Hazmat"]
CONTAINER_TYPES = ["20' Dry", "40' Dry", "40' HC", "20' Reefer", "40' Reefer"]

# Base weekly revenue (USD) and capacity (TEU) per lane — realistic order of magnitude
LANE_BASE = {
    "Asia – North Europe":              {"revenue": 4_200_000, "capacity": 6_000},
    "Asia – Mediterranean":             {"revenue": 3_100_000, "capacity": 4_500},
    "Transatlantic Eastbound":          {"revenue": 2_800_000, "capacity": 3_800},
    "Transatlantic Westbound":          {"revenue": 2_600_000, "capacity": 3_600},
    "Asia – North America West Coast":  {"revenue": 3_800_000, "capacity": 5_200},
    "Asia – North America East Coast":  {"revenue": 3_500_000, "capacity": 4_800},
    "Middle East – Europe":             {"revenue": 1_900_000, "capacity": 2_800},
    "Intra-Asia":                       {"revenue": 1_200_000, "capacity": 2_000},
}

# Seasonal multipliers per month (1 = Jan … 12 = Dec)
SEASONAL = {
    1: 0.88, 2: 0.82, 3: 0.94, 4: 0.97,
    5: 1.02, 6: 1.05, 7: 1.08, 8: 1.12,
    9: 1.10, 10: 1.06, 11: 0.98, 12: 0.91,
}

CAMPAIGNS = [
    {
        "campaign_name":  "Peak Season Push – Far East",
        "objective":      "Increase FCL bookings on Asia–Europe lanes during Q3 peak",
        "market":         "Far East",
        "owner":          "Maria Schmidt",
        "start_date":     date(2024, 7, 1),
        "end_date":       date(2024, 9, 30),
        "status":         "Completed",
        "target_kpi":     "+12% revenue vs Q3 2023",
        "actual_kpi":     "+14.3% revenue vs Q3 2023",
        "notes":          "Exceeded target; driven by strong demand from electronics sector",
    },
    {
        "campaign_name":  "Reefer Expansion – Americas",
        "objective":      "Grow reefer share on Transatlantic lanes by promoting cold-chain solutions",
        "market":         "Americas",
        "owner":          "James O'Brien",
        "start_date":     date(2024, 3, 1),
        "end_date":       date(2024, 6, 30),
        "status":         "Completed",
        "target_kpi":     "+8% reefer TEU vs prior period",
        "actual_kpi":     "+5.1% reefer TEU vs prior period",
        "notes":          "Partially achieved; market pricing pressure from competitors",
    },
    {
        "campaign_name":  "Middle East Freight Recovery",
        "objective":      "Stabilise revenue on ME–Europe lane after Red Sea disruption",
        "market":         "Middle East",
        "owner":          "Layla Hassan",
        "start_date":     date(2024, 1, 15),
        "end_date":       date(2024, 4, 30),
        "status":         "Completed",
        "target_kpi":     "Utilisation ≥ 85%",
        "actual_kpi":     "Utilisation 81.2%",
        "notes":          "Below target; longer route via Cape of Good Hope impacted capacity",
    },
    {
        "campaign_name":  "LCL Growth Initiative – Intra-Asia",
        "objective":      "Drive LCL volume on Intra-Asia lanes via new SME customer segment",
        "market":         "Far East",
        "owner":          "Wei Zhang",
        "start_date":     date(2024, 5, 1),
        "end_date":       date(2024, 10, 31),
        "status":         "In Progress",
        "target_kpi":     "+20% LCL bookings vs H1 2024",
        "actual_kpi":     "+11.8% LCL bookings (mid-campaign)",
        "notes":          "On track to partially meet target; final push in Oct",
    },
    {
        "campaign_name":  "Q4 Volume Incentive – All Markets",
        "objective":      "Protect volume in traditionally softer Q4 with early-booking incentives",
        "market":         "All",
        "owner":          "Thomas Bauer",
        "start_date":     date(2024, 10, 1),
        "end_date":       date(2024, 12, 31),
        "status":         "In Progress",
        "target_kpi":     "Utilisation ≥ 80% across all lanes",
        "actual_kpi":     "Utilisation 78.4% (ongoing)",
        "notes":          "Slightly behind; additional outreach planned for Nov",
    },
]


# ── helper: generate weekly dates for full year ───────────────────────────────
def weekly_mondays(year: int = 2024):
    d = date(year, 1, 1)
    # advance to first Monday
    d += timedelta(days=(7 - d.weekday()) % 7)
    while d.year == year:
        yield d
        d += timedelta(weeks=1)


# ── Sheet 1: Revenue Records ──────────────────────────────────────────────────
def build_revenue_records() -> pd.DataFrame:
    rows = []
    weeks = list(weekly_mondays(2024))

    for lane in TRADE_LANES:
        base_rev = LANE_BASE[lane]["revenue"]
        base_cap = LANE_BASE[lane]["capacity"]

        # choose 2 products per lane per week for realism
        lane_products = random.sample(PRODUCTS, k=3)

        for week_start in weeks:
            month = week_start.month
            season = SEASONAL[month]

            for product in lane_products:
                # stochastic variation around seasonal trend
                noise      = np.random.normal(1.0, 0.07)
                revenue    = round(base_rev * season * noise / 3, 2)          # split across 3 products
                target_rev = round(base_rev * season / 3 * 1.05, 2)          # target = base + 5% stretch

                util_noise       = np.random.normal(0.0, 0.04)
                utilisation_rate = round(min(max(0.68 + (season - 0.9) * 0.3 + util_noise, 0.50), 0.99), 4)
                capacity         = round(base_cap / 3)
                bookings         = round(capacity * utilisation_rate)

                container = random.choice(CONTAINER_TYPES)
                origin    = random.choice(LANE_ORIGINS[lane])
                dest      = random.choice(LANE_DESTINATIONS[lane])

                rows.append({
                    "report_date":      week_start,
                    "trade_lane":       lane,
                    "origin_port":      origin,
                    "destination_port": dest,
                    "market":           MARKETS[lane],
                    "product_type":     product,
                    "container_type":   container,
                    "bookings_teu":     bookings,
                    "revenue_usd":      revenue,
                    "target_revenue_usd": target_rev,
                    "capacity_teu":     capacity,
                    "utilisation_rate": utilisation_rate,
                    "source_file":      "QlikView_Export_2024.qvd",
                })

    df = pd.DataFrame(rows)
    df["report_date"] = pd.to_datetime(df["report_date"])
    df.sort_values(["report_date", "trade_lane", "product_type"], inplace=True)
    df.reset_index(drop=True, inplace=True)
    return df


# ── Sheet 2: Campaign Tracker ─────────────────────────────────────────────────
def build_campaigns() -> pd.DataFrame:
    rows = []
    for c in CAMPAIGNS:
        delta_days = (c["end_date"] - c["start_date"]).days
        duration   = f"{delta_days} days"
        rows.append({**c, "duration": duration})
    return pd.DataFrame(rows)


# ── Sheet 3: KPI Snapshots (monthly rollup) ───────────────────────────────────
def build_kpi_snapshots(df_rev: pd.DataFrame) -> pd.DataFrame:
    df = df_rev.copy()
    df["month"] = df["report_date"].dt.to_period("M")

    monthly = (
        df.groupby("month")
        .agg(
            revenue_total    =("revenue_usd",       "sum"),
            target_total     =("target_revenue_usd","sum"),
            bookings_total   =("bookings_teu",      "sum"),
            utilisation_avg  =("utilisation_rate",  "mean"),
            record_count     =("revenue_usd",       "count"),
        )
        .reset_index()
    )

    monthly["revenue_gap_usd"]   = monthly["revenue_total"] - monthly["target_total"]
    monthly["gap_pct"]           = monthly["revenue_gap_usd"] / monthly["target_total"]
    monthly["campaign_count"]    = [
        sum(
            1 for c in CAMPAIGNS
            if c["start_date"] <= pd.Period(str(m), "M").end_time.date()
            and c["end_date"]  >= pd.Period(str(m), "M").start_time.date()
        )
        for m in monthly["month"]
    ]
    # synthetic data quality score (90–98%)
    monthly["data_quality_score"] = [round(random.uniform(0.90, 0.98), 4) for _ in range(len(monthly))]
    monthly["snapshot_date"]      = monthly["month"].apply(lambda p: p.end_time.date())
    monthly["scope"]              = "All Lanes"

    monthly = monthly[[
        "snapshot_date", "scope", "revenue_total", "target_total",
        "bookings_total", "utilisation_avg", "revenue_gap_usd",
        "gap_pct", "campaign_count", "data_quality_score", "record_count",
    ]]
    return monthly


# ── Sheet 4: Data Quality Log ────────────────────────────────────────────────
def build_quality_log(df_rev: pd.DataFrame) -> pd.DataFrame:
    """
    Demonstrates the kind of data quality issues a revenue analyst encounters
    when extracting data from QlikView — missing values, duplicate rows,
    inconsistent naming, and out-of-range figures.
    """
    issues = []
    sample = df_rev.sample(n=25, random_state=7).copy()

    issue_types = [
        ("Missing Value",        "revenue_usd",      "Revenue field blank in source export"),
        ("Missing Value",        "utilisation_rate",  "Utilisation not populated for this booking"),
        ("Duplicate Record",     "report_date",       "Row appears twice in QlikView extract"),
        ("Inconsistent Naming",  "trade_lane",        "Lane name format differs from master list"),
        ("Out-of-Range Value",   "utilisation_rate",  "Utilisation > 100% — data entry error"),
        ("Invalid Date",         "report_date",       "Date falls outside reporting period"),
        ("Missing Value",        "origin_port",       "Port code not mapped in reference table"),
    ]

    for i, (_, row) in enumerate(sample.iterrows()):
        issue_type, field, description = random.choice(issue_types)
        issues.append({
            "issue_id":        f"DQ-{i+1:03d}",
            "report_date":     row["report_date"].date(),
            "trade_lane":      row["trade_lane"],
            "affected_field":  field,
            "issue_type":      issue_type,
            "description":     description,
            "severity":        random.choice(["High", "Medium", "Low"]),
            "status":          random.choice(["Open", "Resolved", "In Review"]),
            "resolved_by":     random.choice(["Maria Schmidt", "Thomas Bauer", "", ""]),
        })

    return pd.DataFrame(issues)


# ── Excel writer ─────────────────────────────────────────────────────────────
HEADER_FILL  = PatternFill("solid", fgColor="003366")   # Hapag-Lloyd navy
HEADER_FONT  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
ROW_FONT     = Font(name="Arial", size=10)
ALT_FILL     = PatternFill("solid", fgColor="EBF0F8")   # light blue-grey
BORDER_SIDE  = Side(style="thin", color="BFCCE0")
CELL_BORDER  = Border(
    left=BORDER_SIDE, right=BORDER_SIDE,
    top=BORDER_SIDE,  bottom=BORDER_SIDE,
)


def style_header_row(ws, row: int, n_cols: int):
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = CELL_BORDER


def style_data_rows(ws, start_row: int, end_row: int, n_cols: int):
    for r in range(start_row, end_row + 1):
        fill = ALT_FILL if r % 2 == 0 else None
        for col in range(1, n_cols + 1):
            cell = ws.cell(row=r, column=col)
            cell.font   = ROW_FONT
            cell.border = CELL_BORDER
            cell.alignment = Alignment(vertical="center")
            if fill:
                cell.fill = fill


def auto_col_width(ws, min_width=10, max_width=40):
    for col_cells in ws.columns:
        length = max(
            len(str(c.value)) if c.value is not None else 0
            for c in col_cells
        )
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = (
            min(max(length + 3, min_width), max_width)
        )


def write_sheet(ws, df: pd.DataFrame, sheet_title: str, freeze_col: int = 1):
    """Write a DataFrame to a worksheet with full formatting."""

    # ── title row ────────────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df.columns))
    title_cell = ws.cell(row=1, column=1, value=sheet_title)
    title_cell.font      = Font(name="Arial", bold=True, size=13, color="003366")
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    title_cell.fill      = PatternFill("solid", fgColor="D9E4F0")
    ws.row_dimensions[1].height = 22

    # ── header row ───────────────────────────────────────────────────────────
    headers = [c.replace("_", " ").title() for c in df.columns]
    for col_idx, header in enumerate(headers, start=1):
        ws.cell(row=2, column=col_idx, value=header)
    style_header_row(ws, row=2, n_cols=len(headers))
    ws.row_dimensions[2].height = 30

    # ── data rows ────────────────────────────────────────────────────────────
    for row_idx, (_, row) in enumerate(df.iterrows(), start=3):
        for col_idx, (col_name, value) in enumerate(row.items(), start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)

            # number formatting
            if "revenue" in col_name or "gap_usd" in col_name:
                cell.number_format = '#,##0'
            elif "rate" in col_name or "pct" in col_name or "score" in col_name or "utilisation" in col_name:
                cell.number_format = '0.0%'
            elif "teu" in col_name or "bookings" in col_name or "count" in col_name:
                cell.number_format = '#,##0'
            elif "date" in col_name:
                cell.number_format = 'YYYY-MM-DD'

    style_data_rows(ws, start_row=3, end_row=2 + len(df), n_cols=len(df.columns))

    # ── freeze panes & auto-filter ───────────────────────────────────────────
    ws.freeze_panes = ws.cell(row=3, column=freeze_col + 1)
    ws.auto_filter.ref = (
        f"A2:{get_column_letter(len(df.columns))}2"
    )

    auto_col_width(ws)


def write_workbook(
    df_rev:     pd.DataFrame,
    df_camp:    pd.DataFrame,
    df_kpi:     pd.DataFrame,
    df_quality: pd.DataFrame,
    path:       str,
):
    wb = openpyxl.Workbook()

    # ── sheet 1: Revenue Records ─────────────────────────────────────────────
    ws1 = wb.active
    ws1.title = "Revenue_Records"
    write_sheet(ws1, df_rev, "Revenue Records — Weekly Data 2024 (Source: QlikView)")

    # ── sheet 2: Campaign Tracker ────────────────────────────────────────────
    ws2 = wb.create_sheet("Campaign_Tracker")
    write_sheet(ws2, df_camp, "Campaign Tracker — 2024 Commercial Campaigns")

    # ── sheet 3: KPI Snapshots ───────────────────────────────────────────────
    ws3 = wb.create_sheet("KPI_Snapshots")
    write_sheet(ws3, df_kpi, "KPI Snapshots — Monthly Rollup 2024")

    # ── sheet 4: Data Quality Log ────────────────────────────────────────────
    ws4 = wb.create_sheet("Data_Quality_Log")
    write_sheet(ws4, df_quality, "Data Quality Log — Issues Identified in QlikView Export")

    # ── metadata sheet ───────────────────────────────────────────────────────
    ws_meta = wb.create_sheet("_Metadata")
    meta_rows = [
        ("Project",       "Shipping Revenue Management Dashboard"),
        ("Author",        "Niloy — Portfolio Project"),
        ("Data Source",   "Synthetic data modelled on QlikView shipping exports"),
        ("Period",        "Jan 2024 – Dec 2024 (weekly granularity)"),
        ("Trade Lanes",   str(len(TRADE_LANES))),
        ("Total Records", ""),   # filled below
        ("Generated",     str(date.today())),
        ("",              ""),
        ("Sheet Guide",   ""),
        ("Revenue_Records",  "Weekly revenue, bookings, utilisation per trade lane & product"),
        ("Campaign_Tracker", "5 commercial campaigns with target vs actual KPIs"),
        ("KPI_Snapshots",    "Monthly aggregated KPIs — connect Power BI to this sheet"),
        ("Data_Quality_Log", "Sample data quality issues for demonstration"),
    ]
    for r, (k, v) in enumerate(meta_rows, start=1):
        ws_meta.cell(row=r, column=1, value=k).font = Font(name="Arial", bold=True, size=10)
        ws_meta.cell(row=r, column=2, value=v).font = Font(name="Arial", size=10)
    ws_meta.column_dimensions["A"].width = 22
    ws_meta.column_dimensions["B"].width = 60

    # patch total records
    ws_meta.cell(row=6, column=2, value=len(df_rev))

    wb.save(path)
    print(f"✓ Workbook saved → {path}")


# ── main ──────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    print("Generating revenue records …")
    df_rev = build_revenue_records()
    print(f"  {len(df_rev):,} rows across {df_rev['trade_lane'].nunique()} trade lanes")

    print("Building campaign tracker …")
    df_camp = build_campaigns()

    print("Rolling up KPI snapshots …")
    df_kpi = build_kpi_snapshots(df_rev)

    print("Generating data quality log …")
    df_quality = build_quality_log(df_rev)

    output_path = "/home/claude/hapag_lloyd_revenue_data.xlsx"
    print(f"Writing workbook → {output_path}")
    write_workbook(df_rev, df_camp, df_kpi, df_quality, output_path)

    print("\n── Summary ─────────────────────────────────────────────────────")
    print(f"  Revenue records : {len(df_rev):,}")
    print(f"  Campaigns       : {len(df_camp)}")
    print(f"  KPI months      : {len(df_kpi)}")
    print(f"  Quality issues  : {len(df_quality)}")
    total_rev = df_rev["revenue_usd"].sum()
    print(f"  Total revenue   : ${total_rev:,.0f}")
    print("────────────────────────────────────────────────────────────────")
