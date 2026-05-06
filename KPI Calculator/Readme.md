# 📦 Logistics KPI Calculator & Report Generator

A Python tool for calculating and reporting key logistics KPIs from shipment data.
Built to automate daily management reporting — replaces manual Excel work.

## 📊 KPIs Calculated

| KPI | Description |
|-----|-------------|
| **OTD Rate** | On-Time Delivery % |
| **ETA Deviation** | Avg & max days late vs planned ETA |
| **Claim Rate** | % of shipments with damage/dispute claims |
| **Cost per km** | Transport cost efficiency (PLN/km) |
| **Carrier Breakdown** | OTD, claim rate and cost per carrier |

## 🚀 Quick Start

```bash
# Install dependency
pip install openpyxl

# Run with sample data
python kpi_calculator.py
```

## 📁 Input Format

CSV file (`shipments.csv`) with columns:

```
shipment_id, carrier, route, planned_date, actual_date,
planned_eta, actual_eta, distance_km, cost_pln, has_claim
```

Dates accepted: `YYYY-MM-DD`, `DD.MM.YYYY`, `DD/MM/YYYY`

## 📤 Output

**Console report:**
```
====================================================
  LOGISTICS KPI REPORT  April 2026
====================================================
  Total shipments        : 20
  OTD Rate               : 70.0%  (14 on time, 6 late)
  Claim Rate             : 25.0%  (5 claims)
  Avg ETA Deviation      : 0.55 days
  Avg Cost per km        : 3.76 PLN/km
  Total Transport Cost   : 24,180 PLN
====================================================
```

**Excel report** (`kpi_report.xlsx`) with 3 sheets:
- `KPI Summary` — color-coded metrics overview
- `Carrier Breakdown` — performance by carrier with status flags
- `Raw Data` — full shipment log with on-time/claim indicators

## 🛠 Tech Stack

- Python 3.8+
- `openpyxl` for Excel generation
- Standard library only (csv, datetime, statistics, os)

## 💡 Background

Built to automate the daily KPI reporting I was doing manually in Excel
during my work as a Logistics & Procurement Specialist.
Reduced report preparation time from ~45 min to under 10 seconds.

## Author

**Andrii Shapovalov**
[linkedin.com/in/andrii-shapovalov-96878b247](https://linkedin.com/in/andrii-shapovalov-96878b247)