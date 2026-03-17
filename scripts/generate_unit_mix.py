#!/usr/bin/env python3
"""
Rent Roll Unit Mix Generator

Reads normalized rent roll JSON from stdin (or --input file),
produces a professional underwriting-grade .xlsx workbook with three sheets:
  1. Unit Mix Summary (grouped by floor plan)
  2. Rent Roll Detail (cleaned, one row per unit)
  3. Anomalies (flagged items)

Usage:
  echo '<json>' | python3 generate_unit_mix.py --output property_unit_mix.xlsx
  python3 generate_unit_mix.py --input data.json --output property_unit_mix.xlsx
"""

import json
import sys
import argparse
from datetime import datetime, date
from statistics import mean, stdev
from collections import defaultdict

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers, NamedStyle
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule


# ---------------------------------------------------------------------------
# Style constants
# ---------------------------------------------------------------------------

HEADER_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill(start_color="2F3542", end_color="2F3542", fill_type="solid")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)
HEADER_BORDER = Border(
    bottom=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    left=Side(style="thin", color="D5D8DC"),
    right=Side(style="thin", color="D5D8DC"),
)

SUBHEADER_FONT = Font(name="Calibri", size=10, bold=True, color="2F3542")
SUBHEADER_FILL = PatternFill(start_color="E8ECEF", end_color="E8ECEF", fill_type="solid")

DATA_FONT = Font(name="Calibri", size=10)
DATA_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
DATA_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
DATA_BORDER = Border(
    bottom=Side(style="hair", color="D5D8DC"),
    left=Side(style="hair", color="D5D8DC"),
    right=Side(style="hair", color="D5D8DC"),
)

SUMMARY_FONT = Font(name="Calibri", size=10, bold=True)
SUMMARY_FILL = PatternFill(start_color="F0F3F5", end_color="F0F3F5", fill_type="solid")
SUMMARY_BORDER_TOP = Border(
    top=Side(style="medium", color="2F3542"),
    bottom=Side(style="double", color="2F3542"),
)

GPR_FONT = Font(name="Calibri", size=10, bold=True, italic=True)
GPR_FILL = PatternFill(start_color="FAFAFA", end_color="FAFAFA", fill_type="solid")

TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="2F3542")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="636E72")

# Anomaly severity fills
SEV_CRITICAL = PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid")
SEV_WARNING = PatternFill(start_color="FEF5E7", end_color="FEF5E7", fill_type="solid")
SEV_INFO = PatternFill(start_color="EBF5FB", end_color="EBF5FB", fill_type="solid")

# Status color fills for detail sheet
STATUS_OCCUPIED = PatternFill(start_color="E8F8F5", end_color="E8F8F5", fill_type="solid")
STATUS_VACANT = PatternFill(start_color="FDEDEC", end_color="FDEDEC", fill_type="solid")
STATUS_OTHER = PatternFill(start_color="F2F3F4", end_color="F2F3F4", fill_type="solid")

# Number formats
FMT_CURRENCY = '"$"#,##0'
FMT_CURRENCY_DEC = '"$"#,##0.00'
FMT_PCT = '0.0%'
FMT_INT = '#,##0'
FMT_DATE = 'MM/DD/YYYY'


# ---------------------------------------------------------------------------
# Helper functions
# ---------------------------------------------------------------------------

def safe_float(val, default=0.0):
    """Convert a value to float, returning default if it can't be parsed."""
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    try:
        cleaned = str(val).replace("$", "").replace(",", "").replace(" ", "").strip()
        if cleaned == "" or cleaned == "-":
            return default
        return float(cleaned)
    except (ValueError, TypeError):
        return default


def safe_int(val, default=0):
    """Convert a value to int."""
    return int(safe_float(val, default))


def parse_date(val):
    """Try to parse a date string into a date object."""
    if val is None:
        return None
    if isinstance(val, date):
        return val
    if isinstance(val, datetime):
        return val.date()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%m-%d-%Y", "%Y/%m/%d", "%d-%b-%Y", "%d-%b-%y"):
        try:
            return datetime.strptime(str(val).strip(), fmt).date()
        except (ValueError, TypeError):
            continue
    return None


def auto_column_width(ws, min_width=8, max_width=30):
    """Set column widths based on content length."""
    for col_idx, column_cells in enumerate(ws.columns, 1):
        max_length = 0
        for cell in column_cells:
            if cell.value is not None:
                cell_length = len(str(cell.value))
                if cell_length > max_length:
                    max_length = cell_length
        adjusted = min(max(max_length + 3, min_width), max_width)
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted


def apply_print_settings(ws):
    """Professional print layout for IC memo inclusion."""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# ---------------------------------------------------------------------------
# Core generator
# ---------------------------------------------------------------------------

class UnitMixGenerator:
    """Generate a 3-sheet unit mix workbook from normalized rent roll JSON."""

    # Columns for Sheet 1 - Unit Mix Summary
    SUMMARY_COLS = [
        ("Floor Plan", "text"),
        ("Units", "int"),
        ("SF/Unit", "int"),
        ("Total SF", "int"),
        ("Avg Market Rent", "currency"),
        ("Avg Mkt Rent/SF", "currency_dec"),
        ("Avg In-Place Rent", "currency"),
        ("Avg IP Rent/SF", "currency_dec"),
        ("LTL/Unit", "currency"),
        ("Total LTL", "currency"),
        ("LTL %", "pct"),
        ("Occupancy %", "pct"),
        ("Occupied", "int"),
        ("Vacant", "int"),
    ]

    # Columns for Sheet 2 - Rent Roll Detail
    DETAIL_COLS = [
        ("Unit #", "text"),
        ("Floor Plan", "text"),
        ("SF", "int"),
        ("Status", "text"),
        ("Lease Type", "text"),
        ("Market Rent", "currency"),
        ("In-Place Rent", "currency"),
        ("Loss-to-Lease", "currency"),
        ("Mkt Rent/SF", "currency_dec"),
        ("IP Rent/SF", "currency_dec"),
        ("Concessions", "currency"),
        ("Lease Start", "date"),
        ("Lease End", "date"),
        ("Days to Expiry", "int"),
        ("MTM", "text"),
        ("Renewal", "text"),
        ("Tenant Name", "text"),
    ]

    # Columns for Sheet 3 - Anomalies
    ANOMALY_COLS = [
        ("Unit #", "text"),
        ("Floor Plan", "text"),
        ("Anomaly Type", "text"),
        ("Description", "text"),
        ("Severity", "text"),
    ]

    def __init__(self, data: dict):
        self.property_info = data.get("property", {})
        self.units = data.get("units", [])
        self.anomalies = data.get("anomalies", [])
        self.assumptions = data.get("assumptions", [])
        self.today = date.today()

        # Pre-process units
        for u in self.units:
            u["market_rent"] = safe_float(u.get("market_rent"))
            u["in_place_rent"] = safe_float(u.get("in_place_rent"))
            u["sqft"] = safe_int(u.get("sqft"))
            u["concessions"] = safe_float(u.get("concessions"))
            u["lease_start"] = parse_date(u.get("lease_start"))
            u["lease_end"] = parse_date(u.get("lease_end"))
            u.setdefault("status", "occupied")
            u.setdefault("lease_type", "market")
            u.setdefault("mtm", False)
            u.setdefault("renewal", None)

        self.groups = self._classify_units()
        self.group_metrics = {}
        self.summary = {}

    def _classify_units(self):
        """Group units by lease_type -> floor_plan."""
        groups = defaultdict(lambda: defaultdict(list))
        for unit in self.units:
            lt = unit.get("lease_type", "market")
            fp = unit.get("floor_plan", "Unknown")
            groups[lt][fp].append(unit)

        # Sort lease types: market first, then affordable, then commercial
        type_order = {"market": 0, "affordable": 1, "lihtc": 1, "commercial": 2}
        sorted_groups = dict(sorted(
            groups.items(),
            key=lambda x: type_order.get(x[0].lower(), 99)
        ))

        # Within each lease type, sort floor plans by unit count descending
        for lt in sorted_groups:
            sorted_groups[lt] = dict(sorted(
                sorted_groups[lt].items(),
                key=lambda x: len(x[1]),
                reverse=True
            ))

        return sorted_groups

    def _compute_group_metrics(self, units):
        """Compute all metrics for a floor plan group."""
        total_units = len(units)
        occupied = [u for u in units if u["status"] == "occupied"]
        occupied_count = len(occupied)
        vacant_count = total_units - occupied_count

        # SF
        total_sf = sum(u["sqft"] for u in units)
        avg_sf = total_sf / total_units if total_units else 0
        occupied_sf = sum(u["sqft"] for u in occupied)

        # Market rent (all units)
        market_rents = [u["market_rent"] for u in units if u["market_rent"] > 0]
        avg_market_rent = mean(market_rents) if market_rents else 0
        avg_market_psf = avg_market_rent / avg_sf if avg_sf > 0 else 0

        # In-place rent (occupied only)
        ip_rents = [u["in_place_rent"] for u in occupied if u["in_place_rent"] > 0]
        avg_ip_rent = mean(ip_rents) if ip_rents else 0
        avg_ip_psf = avg_ip_rent / avg_sf if avg_sf > 0 else 0

        # Loss-to-lease (occupied only)
        ltl_values = []
        for u in occupied:
            mr = u["market_rent"]
            ipr = u["in_place_rent"]
            if mr > 0 and ipr > 0:
                ltl_values.append(mr - ipr)

        total_ltl = sum(ltl_values)
        avg_ltl = mean(ltl_values) if ltl_values else 0

        # GPR for this group (all units)
        gpr = sum(u["market_rent"] for u in units)
        occupied_gpr = sum(u["market_rent"] for u in occupied if u["market_rent"] > 0)
        ltl_pct = total_ltl / occupied_gpr if occupied_gpr > 0 else 0

        # Current billable (occupied only)
        current_billable = sum(u["in_place_rent"] for u in occupied)

        # Occupancy
        occupancy = occupied_count / total_units if total_units else 0

        # Concessions
        total_concessions = sum(u["concessions"] for u in occupied)

        # Weighted avg rent per SF (occupied only)
        weighted_avg_psf = current_billable / occupied_sf if occupied_sf > 0 else 0

        return {
            "unit_count": total_units,
            "occupied_count": occupied_count,
            "vacant_count": vacant_count,
            "avg_sf": round(avg_sf),
            "total_sf": total_sf,
            "avg_market_rent": round(avg_market_rent, 2),
            "avg_market_psf": round(avg_market_psf, 2),
            "avg_ip_rent": round(avg_ip_rent, 2),
            "avg_ip_psf": round(avg_ip_psf, 2),
            "avg_ltl": round(avg_ltl, 2),
            "total_ltl": round(total_ltl, 2),
            "ltl_pct": round(ltl_pct, 4),
            "occupancy": round(occupancy, 4),
            "gpr": round(gpr, 2),
            "current_billable": round(current_billable, 2),
            "total_concessions": round(total_concessions, 2),
            "weighted_avg_psf": round(weighted_avg_psf, 2),
        }

    def _compute_property_summary(self):
        """Compute property-wide totals and weighted averages."""
        all_units = self.units
        total_units = len(all_units)
        occupied = [u for u in all_units if u["status"] == "occupied"]
        occupied_count = len(occupied)

        total_sf = sum(u["sqft"] for u in all_units)
        occupied_sf = sum(u["sqft"] for u in occupied)
        avg_sf = total_sf / total_units if total_units else 0

        # Market rent weighted by SF (all units)
        total_market = sum(u["market_rent"] for u in all_units)
        avg_market = total_market / total_units if total_units else 0
        avg_market_psf = total_market / total_sf if total_sf > 0 else 0

        # In-place weighted (occupied only)
        total_ip = sum(u["in_place_rent"] for u in occupied)
        avg_ip = total_ip / occupied_count if occupied_count else 0
        avg_ip_psf = total_ip / occupied_sf if occupied_sf > 0 else 0

        # LTL
        total_ltl = sum(
            u["market_rent"] - u["in_place_rent"]
            for u in occupied
            if u["market_rent"] > 0 and u["in_place_rent"] > 0
        )
        occupied_gpr = sum(u["market_rent"] for u in occupied if u["market_rent"] > 0)
        ltl_pct = total_ltl / occupied_gpr if occupied_gpr > 0 else 0
        avg_ltl = total_ltl / occupied_count if occupied_count else 0

        occupancy = occupied_count / total_units if total_units else 0
        total_concessions = sum(u["concessions"] for u in occupied)

        gpr = total_market
        current_billable = total_ip

        self.summary = {
            "total_units": total_units,
            "occupied_count": occupied_count,
            "vacant_count": total_units - occupied_count,
            "total_sf": total_sf,
            "avg_sf": round(avg_sf),
            "avg_market_rent": round(avg_market, 2),
            "avg_market_psf": round(avg_market_psf, 2),
            "avg_ip_rent": round(avg_ip, 2),
            "avg_ip_psf": round(avg_ip_psf, 2),
            "avg_ltl": round(avg_ltl, 2),
            "total_ltl": round(total_ltl, 2),
            "ltl_pct": round(ltl_pct, 4),
            "ltl_annual": round(total_ltl * 12, 2),
            "occupancy": round(occupancy, 4),
            "gpr_monthly": round(gpr, 2),
            "gpr_annual": round(gpr * 12, 2),
            "current_billable_monthly": round(current_billable, 2),
            "current_billable_annual": round(current_billable * 12, 2),
            "total_concessions": round(total_concessions, 2),
            "anomaly_count": len(self.anomalies),
            "assumption_count": len(self.assumptions),
        }
        return self.summary

    # -------------------------------------------------------------------
    # Sheet builders
    # -------------------------------------------------------------------

    def _write_header_row(self, ws, row, cols):
        """Write a styled header row."""
        for col_idx, (name, _) in enumerate(cols, 1):
            cell = ws.cell(row=row, column=col_idx, value=name)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = HEADER_ALIGN
            cell.border = HEADER_BORDER

    def _write_data_cell(self, ws, row, col, value, fmt_type):
        """Write a data cell with appropriate formatting."""
        cell = ws.cell(row=row, column=col, value=value)
        cell.font = DATA_FONT
        cell.border = DATA_BORDER

        if fmt_type == "text":
            cell.alignment = DATA_ALIGN_LEFT
        elif fmt_type == "currency":
            cell.number_format = FMT_CURRENCY
            cell.alignment = DATA_ALIGN_RIGHT
        elif fmt_type == "currency_dec":
            cell.number_format = FMT_CURRENCY_DEC
            cell.alignment = DATA_ALIGN_RIGHT
        elif fmt_type == "pct":
            cell.number_format = FMT_PCT
            cell.alignment = DATA_ALIGN_RIGHT
        elif fmt_type == "int":
            cell.number_format = FMT_INT
            cell.alignment = DATA_ALIGN_RIGHT
        elif fmt_type == "date":
            if isinstance(value, (date, datetime)):
                cell.number_format = FMT_DATE
            cell.alignment = DATA_ALIGN_RIGHT
        else:
            cell.alignment = DATA_ALIGN_RIGHT

        return cell

    def _build_unit_mix_sheet(self, wb):
        """Sheet 1: Unit Mix Summary grouped by floor plan."""
        ws = wb.active
        ws.title = "Unit Mix Summary"

        prop = self.property_info
        prop_name = prop.get("name", "Property")
        prop_addr = prop.get("address", "")
        as_of = prop.get("as_of_date", self.today.isoformat())

        # Title rows
        max_col = len(self.SUMMARY_COLS)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        title_cell = ws.cell(row=1, column=1, value=prop_name)
        title_cell.font = TITLE_FONT
        title_cell.alignment = Alignment(horizontal="left", vertical="center")

        subtitle = prop_addr
        if subtitle:
            subtitle += f"  |  As of {as_of}"
        else:
            subtitle = f"As of {as_of}"

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        sub_cell = ws.cell(row=2, column=1, value=subtitle)
        sub_cell.font = SUBTITLE_FONT
        sub_cell.alignment = Alignment(horizontal="left", vertical="center")

        # Row 3 blank spacer
        header_row = 4
        self._write_header_row(ws, header_row, self.SUMMARY_COLS)

        current_row = header_row + 1
        has_multiple_lease_types = len(self.groups) > 1

        lease_type_labels = {
            "market": "Market-Rate Units",
            "affordable": "Affordable / LIHTC Units",
            "lihtc": "Affordable / LIHTC Units",
            "commercial": "Commercial Units",
        }

        all_group_metrics = []

        for lease_type, floor_plans in self.groups.items():
            # Section subheader if multiple lease types
            if has_multiple_lease_types:
                label = lease_type_labels.get(lease_type.lower(), f"{lease_type.title()} Units")
                ws.merge_cells(
                    start_row=current_row, start_column=1,
                    end_row=current_row, end_column=max_col
                )
                cell = ws.cell(row=current_row, column=1, value=label)
                cell.font = SUBHEADER_FONT
                cell.fill = SUBHEADER_FILL
                cell.alignment = Alignment(horizontal="left", vertical="center")
                current_row += 1

            for fp_name, units in floor_plans.items():
                metrics = self._compute_group_metrics(units)
                all_group_metrics.append(metrics)

                row_data = [
                    (fp_name, "text"),
                    (metrics["unit_count"], "int"),
                    (metrics["avg_sf"], "int"),
                    (metrics["total_sf"], "int"),
                    (metrics["avg_market_rent"], "currency"),
                    (metrics["avg_market_psf"], "currency_dec"),
                    (metrics["avg_ip_rent"], "currency"),
                    (metrics["avg_ip_psf"], "currency_dec"),
                    (metrics["avg_ltl"], "currency"),
                    (metrics["total_ltl"], "currency"),
                    (metrics["ltl_pct"], "pct"),
                    (metrics["occupancy"], "pct"),
                    (metrics["occupied_count"], "int"),
                    (metrics["vacant_count"], "int"),
                ]

                for col_idx, (val, fmt) in enumerate(row_data, 1):
                    self._write_data_cell(ws, current_row, col_idx, val, fmt)

                current_row += 1

            # Subtotal for this lease type if multiple types
            if has_multiple_lease_types:
                lt_units = []
                for fp_units in floor_plans.values():
                    lt_units.extend(fp_units)
                lt_metrics = self._compute_group_metrics(lt_units)

                ws.cell(row=current_row, column=1, value=f"Subtotal — {lease_type.title()}")
                subtotal_data = [
                    (f"Subtotal — {lease_type.title()}", "text"),
                    (lt_metrics["unit_count"], "int"),
                    (lt_metrics["avg_sf"], "int"),
                    (lt_metrics["total_sf"], "int"),
                    (lt_metrics["avg_market_rent"], "currency"),
                    (lt_metrics["avg_market_psf"], "currency_dec"),
                    (lt_metrics["avg_ip_rent"], "currency"),
                    (lt_metrics["avg_ip_psf"], "currency_dec"),
                    (lt_metrics["avg_ltl"], "currency"),
                    (lt_metrics["total_ltl"], "currency"),
                    (lt_metrics["ltl_pct"], "pct"),
                    (lt_metrics["occupancy"], "pct"),
                    (lt_metrics["occupied_count"], "int"),
                    (lt_metrics["vacant_count"], "int"),
                ]
                for col_idx, (val, fmt) in enumerate(subtotal_data, 1):
                    cell = self._write_data_cell(ws, current_row, col_idx, val, fmt)
                    cell.font = Font(name="Calibri", size=10, bold=True, italic=True)
                    cell.fill = PatternFill(start_color="F7F9FA", end_color="F7F9FA", fill_type="solid")

                current_row += 1

        # Blank row before summary
        current_row += 1

        # Property-wide summary row
        summary = self._compute_property_summary()
        summary_data = [
            ("TOTAL / WEIGHTED AVG", "text"),
            (summary["total_units"], "int"),
            (summary["avg_sf"], "int"),
            (summary["total_sf"], "int"),
            (summary["avg_market_rent"], "currency"),
            (summary["avg_market_psf"], "currency_dec"),
            (summary["avg_ip_rent"], "currency"),
            (summary["avg_ip_psf"], "currency_dec"),
            (summary["avg_ltl"], "currency"),
            (summary["total_ltl"], "currency"),
            (summary["ltl_pct"], "pct"),
            (summary["occupancy"], "pct"),
            (summary["occupied_count"], "int"),
            (summary["vacant_count"], "int"),
        ]

        for col_idx, (val, fmt) in enumerate(summary_data, 1):
            cell = self._write_data_cell(ws, current_row, col_idx, val, fmt)
            cell.font = SUMMARY_FONT
            cell.fill = SUMMARY_FILL
            cell.border = SUMMARY_BORDER_TOP

        current_row += 1

        # GPR row
        gpr_label = ws.cell(row=current_row, column=1, value="Gross Potential Rent (Monthly)")
        gpr_label.font = GPR_FONT
        gpr_label.fill = GPR_FILL
        gpr_cell = ws.cell(row=current_row, column=10, value=summary["gpr_monthly"])
        gpr_cell.number_format = FMT_CURRENCY
        gpr_cell.font = GPR_FONT
        gpr_cell.fill = GPR_FILL
        # Annual
        gpr_ann_label = ws.cell(row=current_row, column=12, value="Annual:")
        gpr_ann_label.font = GPR_FONT
        gpr_ann_label.fill = GPR_FILL
        gpr_ann = ws.cell(row=current_row, column=13, value=summary["gpr_annual"])
        gpr_ann.number_format = FMT_CURRENCY
        gpr_ann.font = GPR_FONT
        gpr_ann.fill = GPR_FILL
        for c in range(1, max_col + 1):
            ws.cell(row=current_row, column=c).fill = GPR_FILL
        current_row += 1

        # Current billable row
        cb_label = ws.cell(row=current_row, column=1, value="Current Billable Revenue (Monthly)")
        cb_label.font = GPR_FONT
        cb_label.fill = GPR_FILL
        cb_cell = ws.cell(row=current_row, column=10, value=summary["current_billable_monthly"])
        cb_cell.number_format = FMT_CURRENCY
        cb_cell.font = GPR_FONT
        cb_cell.fill = GPR_FILL
        cb_ann_label = ws.cell(row=current_row, column=12, value="Annual:")
        cb_ann_label.font = GPR_FONT
        cb_ann_label.fill = GPR_FILL
        cb_ann = ws.cell(row=current_row, column=13, value=summary["current_billable_annual"])
        cb_ann.number_format = FMT_CURRENCY
        cb_ann.font = GPR_FONT
        cb_ann.fill = GPR_FILL
        for c in range(1, max_col + 1):
            ws.cell(row=current_row, column=c).fill = GPR_FILL
        current_row += 1

        # Total concessions row
        conc_label = ws.cell(row=current_row, column=1, value="Total Monthly Concessions")
        conc_label.font = GPR_FONT
        conc_label.fill = GPR_FILL
        conc_cell = ws.cell(row=current_row, column=10, value=summary["total_concessions"])
        conc_cell.number_format = FMT_CURRENCY
        conc_cell.font = GPR_FONT
        conc_cell.fill = GPR_FILL
        for c in range(1, max_col + 1):
            ws.cell(row=current_row, column=c).fill = GPR_FILL
        current_row += 1

        # Total LTL row
        ltl_label = ws.cell(row=current_row, column=1, value="Total Loss-to-Lease (Monthly)")
        ltl_label.font = GPR_FONT
        ltl_label.fill = GPR_FILL
        ltl_cell = ws.cell(row=current_row, column=10, value=summary["total_ltl"])
        ltl_cell.number_format = FMT_CURRENCY
        ltl_cell.font = GPR_FONT
        ltl_cell.fill = GPR_FILL
        ltl_ann_label = ws.cell(row=current_row, column=12, value="Annual:")
        ltl_ann_label.font = GPR_FONT
        ltl_ann_label.fill = GPR_FILL
        ltl_ann = ws.cell(row=current_row, column=13, value=summary["ltl_annual"])
        ltl_ann.number_format = FMT_CURRENCY
        ltl_ann.font = GPR_FONT
        ltl_ann.fill = GPR_FILL
        for c in range(1, max_col + 1):
            ws.cell(row=current_row, column=c).fill = GPR_FILL
        current_row += 2

        # Assumptions row
        if self.assumptions:
            ws.merge_cells(
                start_row=current_row, start_column=1,
                end_row=current_row, end_column=max_col
            )
            assume_cell = ws.cell(
                row=current_row, column=1,
                value="Assumptions: " + " | ".join(self.assumptions)
            )
            assume_cell.font = Font(name="Calibri", size=9, italic=True, color="95A5A6")

        # Freeze panes: below header row, after floor plan column
        ws.freeze_panes = "B5"

        auto_column_width(ws)
        # Override Floor Plan column to be wider
        ws.column_dimensions["A"].width = 20
        apply_print_settings(ws)
        ws.print_title_rows = "1:4"

    def _build_detail_sheet(self, wb):
        """Sheet 2: Rent Roll Detail — one row per unit."""
        ws = wb.create_sheet("Rent Roll Detail")

        self._write_header_row(ws, 1, self.DETAIL_COLS)

        # Sort units by unit number
        sorted_units = sorted(self.units, key=lambda u: str(u.get("unit_number", "")))

        for row_idx, unit in enumerate(sorted_units, 2):
            sqft = unit["sqft"]
            market = unit["market_rent"]
            ip = unit["in_place_rent"]
            status = unit["status"]
            lease_end = unit.get("lease_end")

            ltl = (market - ip) if (market > 0 and ip > 0) else 0
            mkt_psf = (market / sqft) if sqft > 0 else 0
            ip_psf = (ip / sqft) if sqft > 0 else 0

            days_to_expiry = None
            if lease_end and isinstance(lease_end, date):
                days_to_expiry = (lease_end - self.today).days

            mtm = "Yes" if unit.get("mtm") else ""
            renewal = ""
            if unit.get("renewal") is True:
                renewal = "Yes"
            elif unit.get("renewal") is False:
                renewal = "No"

            row_values = [
                (unit.get("unit_number", ""), "text"),
                (unit.get("floor_plan", ""), "text"),
                (sqft, "int"),
                (status.title(), "text"),
                (unit.get("lease_type", "market").title(), "text"),
                (market if market > 0 else None, "currency"),
                (ip if ip > 0 else None, "currency"),
                (ltl, "currency"),
                (mkt_psf if mkt_psf > 0 else None, "currency_dec"),
                (ip_psf if ip_psf > 0 else None, "currency_dec"),
                (unit["concessions"] if unit["concessions"] > 0 else None, "currency"),
                (unit.get("lease_start"), "date"),
                (lease_end, "date"),
                (days_to_expiry, "int"),
                (mtm, "text"),
                (renewal, "text"),
                (unit.get("tenant_name", ""), "text"),
            ]

            for col_idx, (val, fmt) in enumerate(row_values, 1):
                self._write_data_cell(ws, row_idx, col_idx, val, fmt)

            # Status color coding
            status_cell = ws.cell(row=row_idx, column=4)
            if status == "occupied":
                status_cell.fill = STATUS_OCCUPIED
            elif status == "vacant":
                status_cell.fill = STATUS_VACANT
            else:
                status_cell.fill = STATUS_OTHER

            # Expired lease highlighting
            if days_to_expiry is not None and days_to_expiry < 0:
                ws.cell(row=row_idx, column=14).fill = SEV_WARNING

        # Auto-filter
        if len(sorted_units) > 0:
            last_row = len(sorted_units) + 1
            last_col = get_column_letter(len(self.DETAIL_COLS))
            ws.auto_filter.ref = f"A1:{last_col}{last_row}"

        ws.freeze_panes = "A2"
        auto_column_width(ws)
        apply_print_settings(ws)
        ws.print_title_rows = "1:1"

    def _build_anomaly_sheet(self, wb):
        """Sheet 3: Anomalies."""
        ws = wb.create_sheet("Anomalies")

        self._write_header_row(ws, 1, self.ANOMALY_COLS)

        if not self.anomalies:
            ws.merge_cells("A2:E2")
            cell = ws.cell(row=2, column=1, value="No anomalies detected")
            cell.font = Font(name="Calibri", size=10, italic=True, color="95A5A6")
            cell.alignment = Alignment(horizontal="center")
        else:
            sev_fills = {
                "critical": SEV_CRITICAL,
                "warning": SEV_WARNING,
                "info": SEV_INFO,
            }

            for row_idx, anomaly in enumerate(self.anomalies, 2):
                severity = anomaly.get("severity", "info").lower()
                row_fill = sev_fills.get(severity, SEV_INFO)

                row_values = [
                    (anomaly.get("unit_number", ""), "text"),
                    (anomaly.get("floor_plan", ""), "text"),
                    (anomaly.get("type", ""), "text"),
                    (anomaly.get("message", ""), "text"),
                    (severity.title(), "text"),
                ]

                for col_idx, (val, fmt) in enumerate(row_values, 1):
                    cell = self._write_data_cell(ws, row_idx, col_idx, val, fmt)
                    cell.fill = row_fill

            # Auto-filter
            last_row = len(self.anomalies) + 1
            last_col = get_column_letter(len(self.ANOMALY_COLS))
            ws.auto_filter.ref = f"A1:{last_col}{last_row}"

        auto_column_width(ws)
        # Make Description column wider
        ws.column_dimensions["D"].width = 60
        apply_print_settings(ws)

    # -------------------------------------------------------------------
    # Main entry point
    # -------------------------------------------------------------------

    def generate(self, output_path: str):
        """Generate the complete workbook."""
        wb = Workbook()

        self._build_unit_mix_sheet(wb)
        self._build_detail_sheet(wb)
        self._build_anomaly_sheet(wb)

        wb.save(output_path)
        return self._compute_property_summary()


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Generate Unit Mix Excel workbook from normalized rent roll JSON"
    )
    parser.add_argument(
        "--output", "-o", required=True,
        help="Output .xlsx file path"
    )
    parser.add_argument(
        "--input", "-i", default=None,
        help="Input JSON file path (default: read from stdin)"
    )
    args = parser.parse_args()

    try:
        if args.input:
            with open(args.input, "r") as f:
                data = json.load(f)
        else:
            data = json.load(sys.stdin)
    except json.JSONDecodeError as e:
        print(f"Error: Invalid JSON input — {e}", file=sys.stderr)
        sys.exit(1)

    if "units" not in data or not data["units"]:
        print("Error: JSON must contain a non-empty 'units' array", file=sys.stderr)
        sys.exit(1)

    generator = UnitMixGenerator(data)
    summary = generator.generate(args.output)

    # Print summary to stdout for caller to capture
    print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
