# Shipping Revenue Management Dashboard

<div align="center">

![Python](https://img.shields.io/badge/Python-3.11+-3776AB?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-2.0+-150458?style=for-the-badge&logo=pandas&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Power BI](https://img.shields.io/badge/Power%20BI-Dashboard-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
![License](https://img.shields.io/badge/License-MIT-green?style=for-the-badge)

**An internal-style analytics platform modelled on the workflows of a container shipping revenue management team.**  
Covers data preparation, KPI computation, campaign tracking, and executive-style BI reporting —  
end-to-end from raw data generation to a published 4-page Power BI dashboard.

[**→ View Live Dashboard**](https://app.powerbi.com/groups/me/reports/febceb02-6772-4fc9-927a-efa03e69a402/01a26915898b0122e5ac?experience=power-bi)

</div>

---

## Dashboard Preview

| Executive Overview | Trade Lane Analysis |
|---|---|
| ![Executive Overview](screenshots/page1_overview.png) | ![Trade Lane Analysis](screenshots/page2_lanes.png) |

| Campaign Tracker | Data Quality & Governance |
|---|---|
| ![Campaign Tracker](screenshots/page3_campaigns.png) | ![Data Quality](screenshots/page4_quality.png) |

---

## What this project is

This project simulates the end-to-end data workflow of a revenue management team at a global container shipping company. It covers:

- **Data extraction and preparation** — Python pipeline that generates a structured, QlikView-style dataset and writes it to a formatted Excel workbook with named sheets, frozen headers, conditional formatting, and a data quality log
- **KPI computation** — revenue vs target gap, weighted utilisation, trade lane ranking, campaign performance tracking
- **BI reporting** — a 4-page Power BI dashboard with 16 DAX measures, cross-filtering slicers, and an executive layout built for recurring reporting cycles
- **Data governance** — a dedicated quality log tracking missing values, duplicate records, and inconsistent naming from the source extract

The project is deliberately scoped to match the tools and workflows used in a real revenue management role: Excel as the working data layer, Power BI as the reporting layer, and Python as the automation layer that bridges them.

---

## Key metrics

| Metric | Value |
|---|---|
| Total Revenue (2024) | $1.22bn |
| Total Target | $1.28bn |
| Revenue Gap | –$59M (–4.63%) |
| Avg Fleet Utilisation | 71.01% |
| Trade lanes covered | 8 |
| Weekly data rows | 1,272 |
| Campaigns tracked | 5 |
| DAX measures | 16 |
| Dashboard pages | 4 |

---

## Architecture

> **Note:**   
> `hapag_lloyd_revenue_data.xlsx` is generated locally by running `python generate_data.py`.  
> The Python script is the primary data artifact — the Excel file is its output.

```
┌─────────────────────────────────────────────────────────────┐
│                    generate_data.py                         │
│                                                             │
│  Domain constants  →  Data generators  →  Excel writer     │
│  (trade lanes,        (revenue records,   (openpyxl,       │
│   campaigns,           campaigns,          styled sheets,  │
│   products,            KPI snapshots,      frozen headers, │
│   seasonality)         quality log)        auto-filter)    │
└─────────────────────────┬───────────────────────────────────┘
                          │
                          ▼
┌─────────────────────────────────────────────────────────────┐
│              hapag_lloyd_revenue_data.xlsx                  │
│                                                             │
│  Revenue_Records   │  Campaign_Tracker                     │
│  1,272 rows        │  5 campaigns                          │
│  Weekly granularity│  Target vs Actual KPI                 │
│                    │                                        │
│  KPI_Snapshots     │  Data_Quality_Log                     │
│  12 monthly rows   │  25 flagged issues                    │
│  ← Power BI source │  (missing values, duplicates,         │
│                    │   inconsistent naming)                 │
└─────────────────────┬───────────────────────────────────────┘
                      │
                      ▼
┌─────────────────────────────────────────────────────────────┐
│                 Power BI Dashboard                          │
│                                                             │
│  Date_Table (DAX CALENDAR)                                  │
│  + 2 model relationships                                    │
│  + 16 DAX measures                                          │
│                                                             │
│  Page 1: Executive Overview                                 │
│    KPI cards · Revenue vs Target line · Market donut        │
│    Top-lane bar · Monthly KPI table · Slicers               │
│                                                             │
│  Page 2: Trade Lane Analysis                                │
│    Lane × Product matrix · Utilisation scatter              │
│    Stacked monthly revenue bar                              │
│                                                             │
│  Page 3: Campaign Tracker                                   │
│    Status cards · Campaign detail table                     │
│    Revenue by market · Campaigns by status                  │
│                                                             │
│  Page 4: Data Quality & Governance                          │
│    DQ score card · Issue log table                          │
│    Issues by field · Issues by severity                     │
└─────────────────────────────────────────────────────────────┘
```

---

## Repository structure

```
shipping-revenue-dashboard/
│
├── generate_data.py                 # Python data pipeline
├── hapag_lloyd_revenue_data.xlsx    # Generated Excel workbook (data source)
├── PowerBI_Build_Guide.docx         # Step-by-step Power BI build reference
├── README.md
│
└── screenshots/
    ├── page1_overview.png
    ├── page2_lanes.png
    ├── page3_campaigns.png
    └── page4_quality.png
```

---

## Data model

### Revenue_Records
Weekly commercial data modelled on a QlikView export. One row per trade lane / product / week.

| Column | Type | Description |
|---|---|---|
| `report_date` | Date | Week start (Monday) |
| `trade_lane` | Text | e.g. Asia – North Europe |
| `origin_port` | Text | e.g. Shanghai |
| `destination_port` | Text | e.g. Hamburg |
| `market` | Text | Far East / Americas / Middle East |
| `product_type` | Text | FCL Standard / FCL Premium / LCL / Reefer / Hazmat |
| `container_type` | Text | 20' Dry / 40' HC / 40' Reefer etc. |
| `bookings_teu` | Integer | TEU booked |
| `revenue_usd` | Decimal | Actual revenue (USD) |
| `target_revenue_usd` | Decimal | Target revenue with 5% stretch |
| `capacity_teu` | Integer | Total slot capacity |
| `utilisation_rate` | Decimal | bookings / capacity |
| `source_file` | Text | QlikView_Export_2024.qvd |

### Campaign_Tracker
Five commercial campaigns with objective, owner, target KPI, and actual KPI.

### KPI_Snapshots
Monthly rollup of revenue, bookings, utilisation, gap-to-target, campaign count, and data quality score. **This is the primary table Power BI connects to for the Executive Overview.**

### Data_Quality_Log
25 flagged data quality issues demonstrating real-world extraction problems: missing port codes, date range violations, out-of-range utilisation values, and duplicate records.

---

## DAX measures

All 16 measures are defined in the `Revenue_Records` table.

### Revenue & gap
```dax
Total Revenue     = SUM(Revenue_Records[Revenue_USD])
Total Target      = SUM(Revenue_Records[Target_Revenue_USD])
Revenue Gap       = [Total Revenue] - [Total Target]
Gap %             = DIVIDE([Revenue Gap], [Total Target], 0)
Revenue Status    = SWITCH(TRUE(),
                       [Gap %] >= 0.02, "Above Target",
                       [Gap %] >= -0.03, "On Track",
                       "Below Target")
```

### Utilisation
```dax
Total Bookings TEU = SUM(Revenue_Records[Bookings_TEU])
Total Capacity TEU = SUM(Revenue_Records[Capacity_TEU])
Avg Utilisation    = DIVIDE([Total Bookings TEU], [Total Capacity TEU], 0)
```

### Ranking
```dax
Lane Revenue Rank  = RANKX(
                       ALLSELECTED(Revenue_Records[Trade_Lane]),
                       [Total Revenue], , DESC, DENSE)
Is Top 3 Lane      = IF([Lane Revenue Rank] <= 3, "Top 3", "Other")
```

### Dynamic reporting
```dax
Dynamic Period Title = 
    "Revenue Performance: "
    & FORMAT(MIN(Date_Table[Date]), "MMM yyyy")
    & " – "
    & FORMAT(MAX(Date_Table[Date]), "MMM yyyy")
```

---

## Trade lane coverage

| Trade Lane | Market | Base Weekly Revenue |
|---|---|---|
| Asia – North Europe | Far East | $4.2M |
| Asia – Mediterranean | Far East | $3.1M |
| Asia – North America West Coast | Far East | $3.8M |
| Asia – North America East Coast | Far East | $3.5M |
| Transatlantic Eastbound | Americas | $2.8M |
| Transatlantic Westbound | Americas | $2.6M |
| Middle East – Europe | Middle East | $1.9M |
| Intra-Asia | Far East | $1.2M |

Revenue is modelled with seasonal multipliers (peak in Jul–Sep, trough in Feb) and stochastic noise (±7%) to simulate realistic weekly variation.

---

## Campaign results (2024)

| Campaign | Market | Status | Target | Actual |
|---|---|---|---|---|
| Peak Season Push – Far East | Far East | ✅ Completed | +12% revenue vs Q3 2023 | +14.3% (**exceeded**) |
| Reefer Expansion – Americas | Americas | ✅ Completed | +8% reefer TEU | +5.1% (partial) |
| Middle East Freight Recovery | Middle East | ✅ Completed | Utilisation ≥ 85% | 81.2% (below) |
| LCL Growth Initiative – Intra-Asia | Far East | 🔄 In Progress | +20% LCL bookings | +11.8% (mid-campaign) |
| Q4 Volume Incentive – All Markets | All | 🔄 In Progress | Utilisation ≥ 80% | 78.4% (ongoing) |

---

## How to run locally

### Prerequisites
```bash
pip install pandas numpy openpyxl
```

### Generate the dataset
```bash
python generate_data.py
```

Output: `hapag_lloyd_revenue_data.xlsx` with 4 sheets and ~1,272 revenue rows.

### Connect Power BI
1. Open Power BI Desktop
2. Get Data → Excel Workbook → select `hapag_lloyd_revenue_data.xlsx`
3. Load all 4 sheets via Power Query
4. Follow `PowerBI_Build_Guide.docx` for the full build walkthrough

---

## Skills demonstrated

| Area | Detail |
|---|---|
| **Python / Pandas** | Synthetic data generation with seasonal modelling, stochastic noise, domain-realistic values |
| **openpyxl** | Styled Excel output — corporate colour scheme, frozen headers, auto-filter, number formatting |
| **Power Query** | Column type enforcement, renaming, custom calculated columns (Month_Year, Days_Offset) |
| **DAX** | RANKX, SWITCH, DIVIDE, ALLSELECTED, CALCULATE, SAMEPERIODLASTYEAR, VAR/RETURN pattern |
| **Power BI layout** | 4-page executive dashboard, cross-filtering slicers, conditional formatting, corporate theme |
| **Data governance** | Quality log with issue classification (severity, status, affected field, resolver) |
| **Domain knowledge** | Container shipping trade lanes, TEU capacity, utilisation, campaign KPI tracking |

---

## Core Competencies

This project was built to demonstrate the core competencies required in a **Revenue Management working student role** at a global container shipping company:

- Extracting and structuring commercial data from BI tools (modelled on QlikView exports)
- Preparing and maintaining Excel datasets with accuracy and consistency
- Building campaign tracking reports with KPI targets vs actuals
- Producing recurring reporting decks using Power BI
- Translating operational data into clear KPIs for senior stakeholders
- Maintaining a structured, reliable multi-source data workflow

---

## Licence

MIT — free to use, adapt, and reference.
