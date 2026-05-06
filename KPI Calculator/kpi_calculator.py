"""
Logistics KPI Calculator & Report Generator
============================================
Calculates OTD, ETA Deviation, Cost per km, Claim Rate
and generates a formatted Excel management report.

Author: Andrii Shapovalov
"""

import csv
import os
from datetime import datetime
from statistics import mean

# ─────────────────────────────────────────────
# DATA MODEL
# ─────────────────────────────────────────────


class Shipment:
    def __init__(self, row):
        self.shipment_id = row["shipment_id"]
        self.carrier = row["carrier"]
        self.route = row["route"]
        self.planned_date = self._parse(row["planned_date"])
        self.actual_date = self._parse(row["actual_date"])
        self.planned_eta = self._parse(row["planned_eta"])
        self.actual_eta = self._parse(row["actual_eta"])
        self.distance_km = float(row["distance_km"])
        self.cost_pln = float(row["cost_pln"])
        self.has_claim = row["has_claim"].strip().lower() in ("true", "1", "yes")

    @staticmethod
    def _parse(val):
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y"):
            try:
                return datetime.strptime(val.strip(), fmt).date()
            except ValueError:
                continue
        raise ValueError(f"Cannot parse date: {val}")

    @property
    def on_time(self):
        return self.actual_date <= self.planned_date

    @property
    def eta_deviation_days(self):
        return (self.actual_eta - self.planned_eta).days

    @property
    def cost_per_km(self):
        return round(self.cost_pln / self.distance_km, 2) if self.distance_km else 0


# ─────────────────────────────────────────────
# LOADER
# ─────────────────────────────────────────────


def load_shipments(filepath):
    shipments = []
    with open(filepath, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            try:
                shipments.append(Shipment(row))
            except Exception as e:
                print(f"  [SKIP] {row.get('shipment_id', '?')} — {e}")
    return shipments


# ─────────────────────────────────────────────
# KPI ENGINE
# ─────────────────────────────────────────────


def calculate_kpis(shipments):
    if not shipments:
        return {}

    total = len(shipments)
    on_time = sum(1 for s in shipments if s.on_time)
    claims = sum(1 for s in shipments if s.has_claim)
    eta_devs = [s.eta_deviation_days for s in shipments]
    costs_km = [s.cost_per_km for s in shipments]
    total_cost = sum(s.cost_pln for s in shipments)
    total_km = sum(s.distance_km for s in shipments)

    return {
        "total_shipments": total,
        "otd_count": on_time,
        "otd_rate_pct": round(on_time / total * 100, 1),
        "late_count": total - on_time,
        "claim_count": claims,
        "claim_rate_pct": round(claims / total * 100, 1),
        "avg_eta_deviation_days": round(mean(eta_devs), 2),
        "max_eta_deviation_days": max(eta_devs),
        "avg_cost_per_km": round(mean(costs_km), 2),
        "total_cost_pln": round(total_cost, 2),
        "total_distance_km": round(total_km, 1),
        "avg_cost_per_km_fleet": round(total_cost / total_km, 2) if total_km else 0,
    }


def calculate_by_carrier(shipments):
    carriers = {}
    for s in shipments:
        carriers.setdefault(s.carrier, []).append(s)

    result = {}
    for carrier, items in carriers.items():
        total = len(items)
        on_time = sum(1 for s in items if s.on_time)
        claims = sum(1 for s in items if s.has_claim)
        avg_cost = mean(s.cost_per_km for s in items)
        result[carrier] = {
            "shipments": total,
            "otd_rate_pct": round(on_time / total * 100, 1),
            "claim_rate_pct": round(claims / total * 100, 1),
            "avg_cost_per_km": round(avg_cost, 2),
        }
    return result


# ─────────────────────────────────────────────
# CONSOLE REPORT
# ─────────────────────────────────────────────


def print_report(kpis, by_carrier, period=""):
    sep = "=" * 52
    print(f"\n{sep}")
    print(f"  LOGISTICS KPI REPORT  {period}")
    print(sep)
    print(f"  Total shipments        : {kpis['total_shipments']}")
    print(
        f"  OTD Rate               : {kpis['otd_rate_pct']}%  ({kpis['otd_count']} on time, {kpis['late_count']} late)"
    )
    print(
        f"  Claim Rate             : {kpis['claim_rate_pct']}%  ({kpis['claim_count']} claims)"
    )
    print(f"  Avg ETA Deviation      : {kpis['avg_eta_deviation_days']} days")
    print(f"  Max ETA Deviation      : {kpis['max_eta_deviation_days']} days")
    print(f"  Avg Cost per km        : {kpis['avg_cost_per_km']} PLN/km")
    print(f"  Fleet Cost per km      : {kpis['avg_cost_per_km_fleet']} PLN/km")
    print(f"  Total Transport Cost   : {kpis['total_cost_pln']:,.0f} PLN")
    print(f"  Total Distance         : {kpis['total_distance_km']:,.0f} km")
    print(sep)
    print("  CARRIER BREAKDOWN")
    print(sep)
    print(f"  {'Carrier':<14} {'Ships':>5} {'OTD%':>6} {'Claims%':>8} {'PLN/km':>8}")
    print(f"  {'-'*14} {'-'*5} {'-'*6} {'-'*8} {'-'*8}")
    for carrier, d in sorted(by_carrier.items()):
        flag = " ⚠" if d["claim_rate_pct"] > 20 else ""
        print(
            f"  {carrier:<14} {d['shipments']:>5} {d['otd_rate_pct']:>5}% "
            f"{d['claim_rate_pct']:>7}% {d['avg_cost_per_km']:>7}{flag}"
        )
    print(sep)


# ─────────────────────────────────────────────
# EXCEL REPORT
# ─────────────────────────────────────────────


def export_excel(shipments, kpis, by_carrier, output_path):
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("  [INFO] openpyxl not installed — skipping Excel export.")
        print("         Run: pip install openpyxl")
        return

    wb = openpyxl.Workbook()

    # ── Colors ──
    BLUE_DARK = "1F4E79"
    BLUE_LIGHT = "D6E4F0"
    GREEN = "E2EFDA"
    RED = "FFDDC1"
    WHITE = "FFFFFF"
    GRAY = "F2F2F2"

    def hdr(cell, text, bold=True, bg=BLUE_DARK, fg=WHITE, sz=11):
        cell.value = text
        cell.font = Font(bold=bold, color=fg, size=sz, name="Arial")
        cell.fill = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    def val(cell, text, bold=False, bg=WHITE, align="left", num_fmt=None):
        cell.value = text
        cell.font = Font(bold=bold, size=10, name="Arial")
        cell.fill = PatternFill("solid", fgColor=bg)
        cell.alignment = Alignment(horizontal=align, vertical="center")
        if num_fmt:
            cell.number_format = num_fmt

    thin = Side(style="thin", color="CCCCCC")

    def border(cell):
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ═══════════════════════════════════
    # SHEET 1 — SUMMARY
    # ═══════════════════════════════════
    ws1 = wb.active
    ws1.title = "KPI Summary"
    ws1.column_dimensions["A"].width = 30
    ws1.column_dimensions["B"].width = 20

    ws1.row_dimensions[1].height = 30
    hdr(ws1["A1"], "LOGISTICS KPI REPORT", sz=13)
    ws1.merge_cells("A1:B1")
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws1.row_dimensions[2].height = 18
    hdr(ws1["A2"], "Metric", bg=BLUE_DARK)
    hdr(ws1["B2"], "Value", bg=BLUE_DARK)

    rows = [
        ("Total Shipments", kpis["total_shipments"]),
        ("OTD Rate (%)", f"{kpis['otd_rate_pct']}%"),
        ("On-Time Deliveries", kpis["otd_count"]),
        ("Late Deliveries", kpis["late_count"]),
        ("Claim Rate (%)", f"{kpis['claim_rate_pct']}%"),
        ("Total Claims", kpis["claim_count"]),
        ("Avg ETA Deviation (days)", kpis["avg_eta_deviation_days"]),
        ("Max ETA Deviation (days)", kpis["max_eta_deviation_days"]),
        ("Avg Cost per km (PLN)", kpis["avg_cost_per_km"]),
        ("Fleet Cost per km (PLN)", kpis["avg_cost_per_km_fleet"]),
        ("Total Transport Cost (PLN)", f"{kpis['total_cost_pln']:,.0f}"),
        ("Total Distance (km)", f"{kpis['total_distance_km']:,.0f}"),
    ]

    for i, (metric, value) in enumerate(rows, start=3):
        bg = BLUE_LIGHT if i % 2 == 0 else WHITE
        val(ws1[f"A{i}"], metric, bg=bg)
        is_red = "Late" in metric or "Claim" in metric or "Deviation" in metric
        is_green = "OTD" in metric and "%" in str(value) and kpis["otd_rate_pct"] >= 90
        cell_bg = (
            RED
            if is_red and str(value) not in ("0", "0%")
            else GREEN if is_green else bg
        )
        val(ws1[f"B{i}"], value, bold=True, bg=cell_bg, align="center")
        border(ws1[f"A{i}"])
        border(ws1[f"B{i}"])

    # ═══════════════════════════════════
    # SHEET 2 — CARRIER BREAKDOWN
    # ═══════════════════════════════════
    ws2 = wb.create_sheet("Carrier Breakdown")
    headers = [
        "Carrier",
        "Shipments",
        "OTD Rate %",
        "Claim Rate %",
        "Avg PLN/km",
        "Status",
    ]
    col_widths = [16, 12, 12, 14, 12, 12]
    for col, (h, w) in enumerate(zip(headers, col_widths), start=1):
        ws2.column_dimensions[get_column_letter(col)].width = w
        hdr(ws2.cell(row=1, column=col), h)

    for row_i, (carrier, d) in enumerate(sorted(by_carrier.items()), start=2):
        bg = GRAY if row_i % 2 == 0 else WHITE
        status = (
            "⚠ Review" if d["claim_rate_pct"] > 20 or d["otd_rate_pct"] < 80 else "✓ OK"
        )
        sbg = RED if status.startswith("⚠") else GREEN
        data = [
            carrier,
            d["shipments"],
            f"{d['otd_rate_pct']}%",
            f"{d['claim_rate_pct']}%",
            d["avg_cost_per_km"],
            status,
        ]
        for col_i, v in enumerate(data, start=1):
            c = ws2.cell(row=row_i, column=col_i, value=v)
            c.font = Font(size=10, name="Arial")
            c.fill = PatternFill("solid", fgColor=sbg if col_i == 6 else bg)
            c.alignment = Alignment(horizontal="center", vertical="center")
            border(c)

    # ═══════════════════════════════════
    # SHEET 3 — RAW DATA
    # ═══════════════════════════════════
    ws3 = wb.create_sheet("Raw Data")
    raw_headers = [
        "ID",
        "Carrier",
        "Route",
        "Planned Date",
        "Actual Date",
        "ETA Dev (days)",
        "Distance km",
        "Cost PLN",
        "PLN/km",
        "On Time",
        "Claim",
    ]
    col_widths3 = [10, 12, 20, 14, 14, 14, 12, 10, 8, 9, 7]
    for col, (h, w) in enumerate(zip(raw_headers, col_widths3), start=1):
        ws3.column_dimensions[get_column_letter(col)].width = w
        hdr(ws3.cell(row=1, column=col), h)

    for row_i, s in enumerate(shipments, start=2):
        bg = GRAY if row_i % 2 == 0 else WHITE
        row_data = [
            s.shipment_id,
            s.carrier,
            s.route,
            str(s.planned_date),
            str(s.actual_date),
            s.eta_deviation_days,
            s.distance_km,
            s.cost_pln,
            s.cost_per_km,
            "✓" if s.on_time else "✗",
            "✓" if s.has_claim else "",
        ]
        for col_i, v in enumerate(row_data, start=1):
            c = ws3.cell(row=row_i, column=col_i, value=v)
            c.font = Font(size=10, name="Arial")
            cell_bg = RED if col_i == 10 and v == "✗" else GREEN if col_i == 10 else bg
            c.fill = PatternFill("solid", fgColor=cell_bg)
            c.alignment = Alignment(
                horizontal="center" if col_i > 3 else "left", vertical="center"
            )
            border(c)

    wb.save(output_path)
    print(f"  [OK] Excel report saved: {output_path}")


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────


def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    csv_path = os.path.join(base_dir, "shipments.csv")
    xlsx_path = os.path.join(base_dir, "kpi_report.xlsx")

    print("\n  Loading shipment data...")
    shipments = load_shipments(csv_path)
    print(f"  Loaded {len(shipments)} shipments.")

    kpis = calculate_kpis(shipments)
    by_carrier = calculate_by_carrier(shipments)

    print_report(kpis, by_carrier, period="April 2026")
    export_excel(shipments, kpis, by_carrier, xlsx_path)


if __name__ == "__main__":
    main()
