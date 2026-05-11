"""
build_model.py -- Builds a 7-tab Excel underwriting model from extracted OM data.

Tabs: Cover | Assumptions | Unit Mix | Income & Expenses | Debt & Returns | Waterfall | Sensitivity
"""

from __future__ import annotations

import datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.formatting.rule import ColorScaleRule


# ---------------------------------------------------------------------------
# Design System -- Color Palette
# ---------------------------------------------------------------------------
NAVY_FILL    = PatternFill("solid", fgColor="1F3864")   # darkest -- column headers
BLUE_FILL    = PatternFill("solid", fgColor="2E75B6")   # section headers
INPUT_FILL   = PatternFill("solid", fgColor="DEEAF1")   # soft blue for user inputs
CALC_FILL    = PatternFill("solid", fgColor="FFFFFF")   # white for calculated
ALT_FILL     = PatternFill("solid", fgColor="F2F2F2")   # light gray alternating rows
TOTAL_FILL   = PatternFill("solid", fgColor="D6DCE4")   # medium gray for totals/subtotals
MISSING_FILL = PatternFill("solid", fgColor="FFF2CC")   # soft amber for missing data
ORANGE_FILL  = PatternFill("solid", fgColor="ED7D31")   # divider accent

# ---------------------------------------------------------------------------
# Font Hierarchy
# ---------------------------------------------------------------------------
TITLE_FONT   = Font(name="Calibri", size=20, bold=True, color="FFFFFF")
NAVY_FONT    = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
LABEL_FONT   = Font(name="Calibri", size=10, color="000000")
VALUE_FONT   = Font(name="Calibri", size=10, bold=True, color="000000")
NOTE_FONT    = Font(name="Calibri", size=9, italic=True, color="595959")

# Legacy aliases for internal helpers
WHITE_FONT   = SECTION_FONT
BOLD_FONT    = Font(name="Calibri", bold=True, size=10)
REG_FONT     = LABEL_FONT
SMALL_FONT   = Font(name="Calibri", size=9)

# ---------------------------------------------------------------------------
# Borders -- Gray instead of pure black
# ---------------------------------------------------------------------------
GRAY_SIDE    = Side(style="thin", color="BFBFBF")
THIN_BORDER  = Border(
    left=GRAY_SIDE, right=GRAY_SIDE,
    top=GRAY_SIDE,  bottom=GRAY_SIDE,
)
MEDIUM_BOTTOM = Border(bottom=Side(style="medium", color="BFBFBF"))

HOLD_YEARS = 10
MISSING    = "INPUT NEEDED"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def _v(data: dict, *keys, default=None):
    """Safe nested get; returns default if any key is missing/None."""
    obj = data
    for k in keys:
        if not isinstance(obj, dict):
            return default
        obj = obj.get(k)
        if obj is None:
            return default
    return obj


def _cell(ws: Worksheet, row: int, col: int,
          value: Any = None, *,
          fill=None, font=None, fmt=None,
          bold=False, align="left", border=True,
          missing_if_none=False) -> Any:
    """Write a cell and apply common formatting. Returns the cell."""
    c = ws.cell(row=row, column=col)
    if value is None and missing_if_none:
        c.value = MISSING
        c.fill = MISSING_FILL
    else:
        c.value = value
    if fill:
        c.fill = fill
    if font:
        c.font = font
    elif bold:
        c.font = BOLD_FONT
    else:
        c.font = REG_FONT
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if border:
        c.border = THIN_BORDER
    return c


def _header_row(ws: Worksheet, row: int, labels: list[str],
                start_col: int = 1, fill=None, font=None) -> None:
    fill = fill or NAVY_FILL
    font = font or NAVY_FONT
    for i, lbl in enumerate(labels):
        c = ws.cell(row=row, column=start_col + i)
        c.value = lbl
        c.fill  = fill
        c.font  = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = THIN_BORDER


def _freeze(ws: Worksheet, cell: str) -> None:
    ws.freeze_panes = cell


def _col_width(ws: Worksheet, col: int, width: float) -> None:
    ws.column_dimensions[get_column_letter(col)].width = width


def _row_height(ws: Worksheet, row: int, height: float) -> None:
    ws.row_dimensions[row].height = height


def _input_cell(ws, row, col, value, fmt=None, missing_if_none=False):
    """Soft-blue input cell."""
    c = _cell(ws, row, col, value, fill=INPUT_FILL, fmt=fmt,
              missing_if_none=missing_if_none)
    return c


def _calc_cell(ws, row, col, value, fmt=None):
    """White calculation cell."""
    return _cell(ws, row, col, value, fill=CALC_FILL, fmt=fmt)


def _section_bar(ws: Worksheet, row: int, title: str, num_cols: int,
                 start_col: int = 1) -> None:
    """Full-width blue section header bar."""
    end_col = start_col + num_cols - 1
    ws.merge_cells(
        start_row=row, start_column=start_col,
        end_row=row,   end_column=end_col
    )
    c = ws.cell(row=row, column=start_col)
    c.value = title
    c.fill  = BLUE_FILL
    c.font  = SECTION_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(start_col, end_col + 1):
        ws.cell(row=row, column=col).fill   = BLUE_FILL
        ws.cell(row=row, column=col).border = THIN_BORDER
    _row_height(ws, row, 20)


def _apply_print_setup(ws: Worksheet) -> None:
    """Apply landscape print setup to a worksheet."""
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.fitToPage   = True
    ws.page_margins.left   = 0.5
    ws.page_margins.right  = 0.5
    ws.page_margins.top    = 0.75
    ws.page_margins.bottom = 0.75
    ws.print_options.gridLines = False


# ===========================================================================
# TAB 1 -- COVER
# ===========================================================================
def build_cover(wb: openpyxl.Workbook, data: dict, metrics: dict) -> None:
    ws = wb.active
    ws.title = "Cover"
    ws.sheet_view.showGridLines = False

    # Column widths: A=2, B=26, C=18, D=3, E=26, F=18, G=2
    _col_width(ws, 1, 2)
    _col_width(ws, 2, 26)
    _col_width(ws, 3, 18)
    _col_width(ws, 4, 3)
    _col_width(ws, 5, 26)
    _col_width(ws, 6, 18)
    _col_width(ws, 7, 2)

    # -------------------------------------------------------------------------
    # NAVY BANNER rows 2-5
    # -------------------------------------------------------------------------
    for r in range(2, 6):
        for col in range(1, 8):
            c = ws.cell(row=r, column=col)
            c.fill = NAVY_FILL

    # Row 2: Property Name -- white 22pt bold
    ws.merge_cells("B2:F2")
    prop_name = _v(data, "property_name") or "Property Underwriting Model"
    c = ws["B2"]
    c.value = prop_name
    c.font  = Font(name="Calibri", size=22, bold=True, color="FFFFFF")
    c.alignment = Alignment(horizontal="left", vertical="center")
    _row_height(ws, 2, 42)

    # Row 3: Address -- light blue 12pt
    ws.merge_cells("B3:F3")
    addr = _v(data, "address") or ""
    ws["B3"].value = addr
    ws["B3"].font  = Font(name="Calibri", size=12, color="9DC3E6")
    ws["B3"].alignment = Alignment(horizontal="left", vertical="center")
    _row_height(ws, 3, 24)

    # Row 4: Market info -- light blue 10pt
    ws.merge_cells("B4:F4")
    mkt = _v(data, "market") or ""
    sub = _v(data, "submarket") or ""
    mkt_line = " | ".join(x for x in [mkt, sub] if x)
    ws["B4"].value = mkt_line or ""
    ws["B4"].font  = Font(name="Calibri", size=10, color="9DC3E6")
    ws["B4"].alignment = Alignment(horizontal="left", vertical="center")
    _row_height(ws, 4, 20)

    # Row 5: Date -- light blue 9pt italic
    ws.merge_cells("B5:F5")
    ws["B5"].value = f"Analysis Date: {datetime.date.today().strftime('%B %d, %Y')}"
    ws["B5"].font  = Font(name="Calibri", size=9, italic=True, color="9DC3E6")
    ws["B5"].alignment = Alignment(horizontal="left", vertical="center")
    _row_height(ws, 5, 18)

    # -------------------------------------------------------------------------
    # Orange divider at row 6
    # -------------------------------------------------------------------------
    for col in range(1, 8):
        ws.cell(row=6, column=col).fill = ORANGE_FILL
    _row_height(ws, 6, 4)

    # -------------------------------------------------------------------------
    # Helper for metric/fact sections
    # -------------------------------------------------------------------------
    def section_header(row, col_start, col_end, title):
        ws.merge_cells(
            start_row=row, start_column=col_start,
            end_row=row,   end_column=col_end
        )
        c = ws.cell(row=row, column=col_start)
        c.value = title
        c.fill  = BLUE_FILL
        c.font  = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="left", vertical="center")
        _row_height(ws, row, 18)

    def kv_row(row, col_label, col_val, label, value, fmt=None):
        cl = ws.cell(row=row, column=col_label)
        cl.value = label
        cl.font  = LABEL_FONT
        cl.alignment = Alignment(horizontal="left", vertical="center")
        cl.fill  = CALC_FILL

        cv = ws.cell(row=row, column=col_val)
        if value is None:
            cv.value = MISSING
            cv.fill  = MISSING_FILL
        else:
            cv.value = value
            cv.fill  = CALC_FILL
            if fmt:
                cv.number_format = fmt
        cv.font  = VALUE_FONT
        cv.alignment = Alignment(horizontal="right", vertical="center")
        _row_height(ws, row, 19)

    # -------------------------------------------------------------------------
    # LEFT COLUMN -- cols B(2) & C(3)
    # -------------------------------------------------------------------------
    section_header(8, 2, 3, "RETURN METRICS")
    kv_row(9,  2, 3, "LP IRR",             metrics.get("lp_irr"),      "0.00%")
    kv_row(10, 2, 3, "GP IRR",             metrics.get("gp_irr"),      "0.00%")
    kv_row(11, 2, 3, "LP Equity Multiple", metrics.get("lp_multiple"), '0.00"x"')
    kv_row(12, 2, 3, "GP Equity Multiple", metrics.get("gp_multiple"), '0.00"x"')
    kv_row(13, 2, 3, "Avg Cash-on-Cash",   metrics.get("avg_coc"),     "0.00%")

    _row_height(ws, 14, 8)  # spacer

    section_header(15, 2, 3, "DEAL SUMMARY")
    kv_row(16, 2, 3, "Asking Price",      _v(data, "asking_price"),     "$#,##0")
    kv_row(17, 2, 3, "In-Place NOI",      _v(data, "noi_inplace"),      "$#,##0")
    kv_row(18, 2, 3, "Going-in Cap Rate", _v(data, "implied_cap_rate"), "0.00%")

    # -------------------------------------------------------------------------
    # RIGHT COLUMN -- cols E(5) & F(6)
    # -------------------------------------------------------------------------
    section_header(8, 5, 6, "PROPERTY FACTS")

    ptype    = _v(data, "property_type")
    units    = _v(data, "num_units")
    yr_built = _v(data, "year_built")
    total_sf = _v(data, "total_sf")
    price    = _v(data, "asking_price")
    price_per_unit = (price / units) if (price and units) else None
    price_per_sf   = (price / total_sf) if (price and total_sf) else None
    sf_fmt   = f"{total_sf:,.0f}" if total_sf else None

    kv_row(9,  5, 6, "Property Type", ptype,         None)
    kv_row(10, 5, 6, "Units",         units,          "#,##0")
    kv_row(11, 5, 6, "Year Built",    yr_built,       "0")
    kv_row(12, 5, 6, "Total SF",      total_sf,       "#,##0")
    kv_row(13, 5, 6, "Market",        mkt or None,    None)
    kv_row(14, 5, 6, "Submarket",     sub or None,    None)
    kv_row(15, 5, 6, "Price / Unit",  price_per_unit, "$#,##0")
    kv_row(16, 5, 6, "Price / SF",    price_per_sf,   "$#,##0.00")

    _row_height(ws, 17, 8)  # spacer

    # MODEL LEGEND box
    section_header(18, 5, 6, "MODEL LEGEND")
    leg_data = [
        (19, INPUT_FILL,   "Input / Assumption"),
        (20, CALC_FILL,    "Calculated Value"),
        (21, MISSING_FILL, "Input Needed"),
    ]
    for r, leg_fill, leg_label in leg_data:
        swatch = ws.cell(row=r, column=5)
        swatch.fill   = leg_fill
        swatch.border = THIN_BORDER
        txt = ws.cell(row=r, column=6)
        txt.value = leg_label
        txt.font  = LABEL_FONT
        txt.fill  = CALC_FILL
        txt.alignment = Alignment(horizontal="left", vertical="center")
        _row_height(ws, r, 18)

    # -------------------------------------------------------------------------
    # Confidentiality notice
    # -------------------------------------------------------------------------
    note_row = 24
    ws.merge_cells(f"B{note_row}:F{note_row}")
    cn = ws.cell(row=note_row, column=2)
    cn.value = "CONFIDENTIAL -- FOR DISCUSSION PURPOSES ONLY"
    cn.font  = Font(name="Calibri", size=9, italic=True, color="595959")
    cn.alignment = Alignment(horizontal="center", vertical="center")
    _row_height(ws, note_row, 16)


# ===========================================================================
# TAB 2 -- ASSUMPTIONS
# ===========================================================================
def build_assumptions(wb: openpyxl.Workbook, data: dict) -> dict:
    """Returns the assumptions dict (for use by other tabs)."""
    ws = wb.create_sheet("Assumptions")
    ws.sheet_view.showGridLines = False
    _col_width(ws, 1, 32)
    _col_width(ws, 2, 18)
    _col_width(ws, 3, 30)

    _header_row(ws, 1, ["Assumption", "Value", "Notes"], start_col=1)
    _row_height(ws, 1, 22)
    _freeze(ws, "A2")
    _apply_print_setup(ws)

    def section(row, title):
        ws.merge_cells(f"A{row}:C{row}")
        c = ws.cell(row=row, column=1)
        c.value = title
        c.fill  = BLUE_FILL
        c.font  = SECTION_FONT
        c.alignment = Alignment(horizontal="left", vertical="center")
        for col in range(1, 4):
            ws.cell(row=row, column=col).fill   = BLUE_FILL
            ws.cell(row=row, column=col).border = THIN_BORDER
        _row_height(ws, row, 20)

    def row(r, label, value, fmt=None, note="", missing_if_none=False):
        _cell(ws, r, 1, label, fill=CALC_FILL, font=LABEL_FONT)
        _input_cell(ws, r, 2, value, fmt=fmt, missing_if_none=missing_if_none)
        _cell(ws, r, 3, note,  fill=CALC_FILL, font=NOTE_FONT)
        _row_height(ws, r, 18)

    # -- Property / Deal -------------------------------------------------------
    section(2, "PROPERTY & DEAL")
    row(3,  "Purchase Price",             _v(data, "asking_price"),     "$#,##0",  missing_if_none=True)
    row(4,  "Number of Units",            _v(data, "num_units"),        "#,##0",   missing_if_none=True)
    row(5,  "Year Built",                 _v(data, "year_built"),       "0")
    row(6,  "Total SF",                   _v(data, "total_sf"),         "#,##0")
    row(7,  "In-Place Cap Rate",          _v(data, "implied_cap_rate"), "0.00%")
    row(8,  "Hold Period (years)",        10,                           "0")
    row(9,  "Exit Cap Rate",              None,                         "0.00%",   "Stressed exit assumption", missing_if_none=True)
    row(10, "Selling Costs (% of price)", 0.02,                         "0.00%",   "Brokerage + closing")

    # -- Revenue Assumptions ---------------------------------------------------
    section(11, "REVENUE ASSUMPTIONS")
    row(12, "Year 1 GPR (annual)",    _v(data, "gpr_annual"),                    "$#,##0", missing_if_none=True)
    row(13, "Rent Growth Rate",       0.03,                                       "0.00%",  "Annual % increase")
    row(14, "In-Place Vacancy Rate",  _v(data, "vacancy_rate_inplace") or 0.05,  "0.00%")
    row(15, "Stabilized Vacancy",     0.05,                                       "0.00%",  "Target long-run vacancy")
    row(16, "Concession Rate",        0.005,                                      "0.00%",  "% of GPR")
    row(17, "Other Income (Y1)",      0.0,                                        "$#,##0", "Laundry, parking, fees")

    # -- Expense Assumptions ---------------------------------------------------
    section(18, "EXPENSE ASSUMPTIONS")
    exp = _v(data, "expenses") or {}
    row(19, "Real Estate Taxes",     _v(exp, "taxes"),                           "$#,##0", missing_if_none=True)
    row(20, "Insurance",             _v(exp, "insurance"),                       "$#,##0", missing_if_none=True)
    row(21, "Utilities",             _v(exp, "utilities"),                       "$#,##0")
    row(22, "Maintenance & Repairs", _v(exp, "maintenance"),                     "$#,##0")
    row(23, "Management Fee (%EGI)", _v(exp, "management_fee_pct") or 0.05,     "0.00%")
    row(24, "Payroll & Benefits",    _v(exp, "payroll"),                         "$#,##0")
    row(25, "G&A / Admin",           _v(exp, "admin"),                           "$#,##0")
    row(26, "Other Expenses",        _v(exp, "other") or 0.0,                    "$#,##0")
    row(27, "Expense Growth Rate",   0.025,                                       "0.00%",  "Annual % increase")

    # -- Debt ------------------------------------------------------------------
    section(28, "DEBT ASSUMPTIONS")
    debt = _v(data, "debt") or {}
    row(29, "LTV",                  0.65,                                         "0.00%",  "Loan-to-Value")
    row(30, "Interest Rate",        _v(debt, "interest_rate") or None,           "0.000%", missing_if_none=True)
    row(31, "Amortization (years)", _v(debt, "amortization_years") or 30,        "0")
    row(32, "Loan Term (years)",    _v(debt, "loan_term_years") or 10,           "0")
    row(33, "Interest Only Period", 5 if _v(debt, "amortization_years") is None else 0, "0", "Years (0 = full am)")

    # -- Waterfall -------------------------------------------------------------
    section(34, "WATERFALL ASSUMPTIONS")
    row(35, "LP Equity Contribution (%)",      0.90, "0.00%", "% of total equity")
    row(36, "GP Equity Contribution (%)",      0.10, "0.00%", "% of total equity")
    row(37, "Preferred Return (LP)",           0.08, "0.00%", "Cumulative, compounding annually")
    row(38, "Tier 1 LP / GP Split",            0.70, "0.00%", "LP% up to first IRR hurdle")
    row(39, "Tier 1 IRR Hurdle",               0.12, "0.00%", "e.g. 12%")
    row(40, "Tier 2 LP / GP Split",            0.60, "0.00%", "LP% up to second IRR hurdle")
    row(41, "Tier 2 IRR Hurdle",               0.15, "0.00%", "e.g. 15%")
    row(42, "Tier 3 LP / GP Split (above 2nd)", 0.50, "0.00%", "LP% above second hurdle")

    # Collect assumptions into a dict for downstream use.
    # gv() returns None if cell value == MISSING to prevent string propagation.
    def gv(r):
        v = ws.cell(row=r, column=2).value
        if v == MISSING:
            return None
        return v

    return {
        "purchase_price":  gv(3),
        "num_units":       gv(4),
        "hold_years":      int(gv(8) or 10),
        "exit_cap":        gv(9),
        "selling_costs":   gv(10) or 0.02,
        "gpr_y1":          gv(12),
        "rent_growth":     gv(13) or 0.03,
        "vacancy":         gv(15) or 0.05,
        "concession":      gv(16) or 0.005,
        "other_income_y1": gv(17) or 0.0,
        "taxes":           gv(19),
        "insurance":       gv(20),
        "utilities":       gv(21),
        "maintenance":     gv(22),
        "mgmt_fee_pct":    gv(23) or 0.05,
        "payroll":         gv(24),
        "admin":           gv(25),
        "other_exp":       gv(26) or 0.0,
        "exp_growth":      gv(27) or 0.025,
        "ltv":             gv(29) or 0.65,
        "interest_rate":   gv(30),
        "amortization":    int(gv(31) or 30),
        "loan_term":       int(gv(32) or 10),
        "io_period":       int(gv(33) or 0),
        "lp_pct":          gv(35) or 0.90,
        "gp_pct":          gv(36) or 0.10,
        "pref_return":     gv(37) or 0.08,
        "tier1_lp":        gv(38) or 0.70,
        "tier1_hurdle":    gv(39) or 0.12,
        "tier2_lp":        gv(40) or 0.60,
        "tier2_hurdle":    gv(41) or 0.15,
        "tier3_lp":        gv(42) or 0.50,
    }


# ===========================================================================
# TAB 3 -- UNIT MIX
# ===========================================================================
def build_unit_mix(wb: openpyxl.Workbook, data: dict) -> None:
    ws = wb.create_sheet("Unit Mix")
    ws.sheet_view.showGridLines = False
    _apply_print_setup(ws)

    headers = ["Unit Type", "Count", "Avg SF", "In-Place Rent/Mo",
               "Market Rent/Mo", "Annual In-Place GPR", "Annual Market GPR"]
    _header_row(ws, 1, headers)
    _row_height(ws, 1, 22)
    _freeze(ws, "A2")

    widths = [16, 10, 12, 20, 18, 22, 22]
    for i, w in enumerate(widths):
        _col_width(ws, i + 1, w)

    unit_mix = _v(data, "unit_mix") or []

    if not unit_mix:
        for col in range(1, 8):
            _cell(ws, 2, col, MISSING, fill=MISSING_FILL)
        return

    total_units, total_in_place_gpr, total_market_gpr = 0, 0.0, 0.0

    for i, u in enumerate(unit_mix):
        r   = i + 2
        cnt = u.get("count") or 0
        ip  = u.get("in_place_rent")
        mkt = u.get("market_rent")

        ip_gpr  = (ip  * cnt * 12) if (ip  and cnt) else None
        mkt_gpr = (mkt * cnt * 12) if (mkt and cnt) else None

        fill = ALT_FILL if i % 2 == 0 else CALC_FILL

        _cell(ws, r, 1, u.get("type"),   fill=fill, missing_if_none=True)
        _cell(ws, r, 2, cnt,             fill=fill, fmt="#,##0")
        _cell(ws, r, 3, u.get("avg_sf"), fill=fill, fmt="#,##0")
        _cell(ws, r, 4, ip,              fill=fill, fmt="$#,##0", missing_if_none=True)
        _cell(ws, r, 5, mkt,             fill=fill, fmt="$#,##0", missing_if_none=True)
        _cell(ws, r, 6, ip_gpr,          fill=fill, fmt="$#,##0", missing_if_none=True)
        _cell(ws, r, 7, mkt_gpr,         fill=fill, fmt="$#,##0", missing_if_none=True)
        _row_height(ws, r, 18)

        total_units += cnt
        if ip_gpr:  total_in_place_gpr += ip_gpr
        if mkt_gpr: total_market_gpr   += mkt_gpr

    # Totals row
    tr = len(unit_mix) + 2
    _cell(ws, tr, 1, "TOTAL",                         fill=TOTAL_FILL, font=BOLD_FONT, bold=True)
    _cell(ws, tr, 2, total_units,                     fill=TOTAL_FILL, font=BOLD_FONT, fmt="#,##0")
    _cell(ws, tr, 3, None,                            fill=TOTAL_FILL, border=True)
    _cell(ws, tr, 4, None,                            fill=TOTAL_FILL, border=True)
    _cell(ws, tr, 5, None,                            fill=TOTAL_FILL, border=True)
    _cell(ws, tr, 6, total_in_place_gpr or None,      fill=TOTAL_FILL, font=BOLD_FONT, fmt="$#,##0")
    _cell(ws, tr, 7, total_market_gpr   or None,      fill=TOTAL_FILL, font=BOLD_FONT, fmt="$#,##0")
    _row_height(ws, tr, 22)


# ===========================================================================
# TAB 4 -- INCOME & EXPENSES
# ===========================================================================
def build_income_expenses(wb: openpyxl.Workbook, asmp: dict,
                          noi_inplace: float = None) -> list[dict]:
    """Build annual P&L. Returns list of annual cashflow dicts."""
    ws = wb.create_sheet("Income & Expenses")
    ws.sheet_view.showGridLines = False
    _apply_print_setup(ws)

    years = list(range(1, HOLD_YEARS + 1))
    headers = ["Line Item"] + [f"Year {y}" for y in years]
    _header_row(ws, 1, headers)
    _row_height(ws, 1, 22)
    _freeze(ws, "B2")

    _col_width(ws, 1, 32)
    for c in range(2, HOLD_YEARS + 3):
        _col_width(ws, c, 16)

    FMT = "$#,##0"
    PCT = "0.0%"

    def section(row, title):
        _section_bar(ws, row, title, num_cols=HOLD_YEARS + 1, start_col=1)

    def data_row(row, label, values, fmt=FMT, bold=False, fill=None):
        f = fill or (ALT_FILL if bold else CALC_FILL)
        _cell(ws, row, 1, label, fill=f, font=BOLD_FONT if bold else LABEL_FONT)
        for i, v in enumerate(values):
            _cell(ws, row, i + 2, v, fill=f, fmt=fmt, bold=bold)
        _row_height(ws, row, 18)

    def total_row(row, label, values, fmt=FMT):
        """Highlighted total/subtotal row."""
        _cell(ws, row, 1, label, fill=TOTAL_FILL, font=BOLD_FONT, bold=True)
        for i, v in enumerate(values):
            _cell(ws, row, i + 2, v, fill=TOTAL_FILL, fmt=fmt, bold=True)
        _row_height(ws, row, 20)

    def missing_row(row, label):
        _cell(ws, row, 1, label, fill=MISSING_FILL)
        for c in range(2, HOLD_YEARS + 2):
            _cell(ws, row, c, MISSING, fill=MISSING_FILL)
        _row_height(ws, row, 18)

    # -- Build annual projections ---------------------------------------------
    rg   = asmp.get("rent_growth",   0.03)
    eg   = asmp.get("exp_growth",    0.025)
    vac  = asmp.get("vacancy",       0.05)
    con  = asmp.get("concession",    0.005)
    mgmt = asmp.get("mgmt_fee_pct",  0.05)

    gpr_y1   = asmp.get("gpr_y1")
    other_y1 = asmp.get("other_income_y1", 0.0) or 0.0

    def exp_base(key):
        v = asmp.get(key)
        return v or 0.0

    taxes_base = exp_base("taxes")
    ins_base   = exp_base("insurance")
    util_base  = exp_base("utilities")
    maint_base = exp_base("maintenance")
    pay_base   = exp_base("payroll")
    admin_base = exp_base("admin")
    other_base = exp_base("other_exp")

    cashflows = []

    for y in years:
        gf = (1 + rg) ** (y - 1)
        ef = (1 + eg) ** (y - 1)

        gpr   = (gpr_y1 * gf) if gpr_y1 else None
        other = other_y1 * gf

        vac_loss = (-gpr * vac)    if gpr else None
        con_loss = (-gpr * con)    if gpr else None
        egi      = (gpr + vac_loss + con_loss + other) if gpr else None

        taxes    = taxes_base * ef
        ins      = ins_base   * ef
        util     = util_base  * ef
        maint    = maint_base * ef
        mgmt_fee = (egi * mgmt) if egi else None
        pay      = pay_base   * ef
        admin    = admin_base * ef
        other_e  = other_base * ef

        fixed_exp = taxes + ins + util + maint + pay + admin + other_e
        total_exp = (fixed_exp + mgmt_fee) if mgmt_fee is not None else None
        noi       = (egi - total_exp) if (egi is not None and total_exp is not None) else None
        noi_margin = (noi / egi) if (noi is not None and egi and egi != 0) else None

        cashflows.append({
            "year":       y,
            "gpr":        gpr,
            "vac_loss":   vac_loss,
            "con_loss":   con_loss,
            "other":      other,
            "egi":        egi,
            "taxes":      -taxes,
            "ins":        -ins,
            "util":       -util,
            "maint":      -maint,
            "mgmt":       -mgmt_fee if mgmt_fee else None,
            "pay":        -pay,
            "admin":      -admin,
            "other_exp":  -other_e,
            "total_exp":  -total_exp if total_exp else None,
            "noi":        noi,
            "noi_margin": noi_margin,
        })

    def ys(key): return [cf.get(key) for cf in cashflows]

    # -- Write rows -----------------------------------------------------------
    section(2, "REVENUE")

    if gpr_y1:
        data_row(3, "Gross Potential Rent (GPR)", ys("gpr"),      FMT)
        data_row(4, "  (-) Vacancy Loss",          ys("vac_loss"), FMT)
        data_row(5, "  (-) Concessions",            ys("con_loss"), FMT)
        data_row(6, "  (+) Other Income",           ys("other"),    FMT)
        total_row(7, "EFFECTIVE GROSS INCOME (EGI)", ys("egi"))
    else:
        missing_row(3, "Gross Potential Rent (GPR) -- INPUT NEEDED")
        for r in [4, 5, 6, 7]:
            missing_row(r, "")

    section(9, "OPERATING EXPENSES")

    def exp_row(row, label, key, base_val):
        if base_val:
            data_row(row, label, ys(key), FMT)
        else:
            missing_row(row, f"{label} -- INPUT NEEDED")

    exp_row(10, "  Real Estate Taxes",    "taxes", taxes_base)
    exp_row(11, "  Insurance",            "ins",   ins_base)
    exp_row(12, "  Utilities",            "util",  util_base)
    exp_row(13, "  Maintenance & Repair", "maint", maint_base)
    data_row(14, "  Management Fee",      ys("mgmt"), FMT)
    exp_row(15, "  Payroll & Benefits",   "pay",   pay_base)
    exp_row(16, "  G&A / Admin",          "admin", admin_base)
    data_row(17, "  Other Expenses",      ys("other_exp"), FMT)
    total_row(19, "TOTAL OPERATING EXPENSES", ys("total_exp"))

    section(21, "NET OPERATING INCOME")
    total_row(22, "NOI", ys("noi"))
    _row_height(ws, 22, 22)

    # NOI Margin %
    data_row(23, "NOI Margin %", ys("noi_margin"), fmt=PCT)

    # NOI cross-check vs. extracted NOI (noi_inplace parameter)
    noi_y1 = cashflows[0]["noi"] if cashflows else None
    cross_row = 25
    if noi_inplace and noi_y1:
        discrepancy = abs(noi_y1 - noi_inplace) / noi_inplace if noi_inplace else 0
        ok = discrepancy <= 0.05
        ws.merge_cells(
            start_row=cross_row, start_column=1,
            end_row=cross_row, end_column=HOLD_YEARS + 1
        )
        cc = ws.cell(row=cross_row, column=1)
        cc.value = (
            f"NOI Cross-check: Extracted NOI = ${noi_inplace:,.0f}  |  "
            f"Model Y1 NOI = ${noi_y1:,.0f}  |  "
            f"Delta = {discrepancy:.1%}  |  "
            f"{'Within 5% tolerance -- OK' if ok else 'Exceeds 5% tolerance -- review inputs'}"
        )
        cc.font = Font(name="Calibri", size=9, italic=True,
                       color="008000" if ok else "FF0000",
                       bold=not ok)
        cc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cc.fill = CALC_FILL
        _row_height(ws, cross_row, 20)

    # -------------------------------------------------------------------------
    # Formula linkage -- overwrite static values with live Excel formulas.
    # Changing any Assumptions tab input cascades through the entire model.
    # -------------------------------------------------------------------------
    for y in years:
        col = y + 1
        L   = get_column_letter(col)
        P   = get_column_letter(col - 1)   # prior-year col (unused when y==1)

        if y == 1:
            ws.cell(row=3,  column=col).value = "=IF(ISNUMBER(Assumptions!$B$12),Assumptions!$B$12,0)"
            ws.cell(row=4,  column=col).value = f"=-{L}3*Assumptions!$B$14"
            ws.cell(row=6,  column=col).value = "=IF(ISNUMBER(Assumptions!$B$17),Assumptions!$B$17,0)"
            ws.cell(row=10, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$19),Assumptions!$B$19,0)"
            ws.cell(row=11, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$20),Assumptions!$B$20,0)"
            ws.cell(row=12, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$21),Assumptions!$B$21,0)"
            ws.cell(row=13, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$22),Assumptions!$B$22,0)"
            ws.cell(row=15, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$24),Assumptions!$B$24,0)"
            ws.cell(row=16, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$25),Assumptions!$B$25,0)"
            ws.cell(row=17, column=col).value = "=-IF(ISNUMBER(Assumptions!$B$26),Assumptions!$B$26,0)"
        else:
            ws.cell(row=3,  column=col).value = f"={P}3*(1+Assumptions!$B$13)"
            ws.cell(row=4,  column=col).value = f"=-{L}3*Assumptions!$B$15"
            ws.cell(row=6,  column=col).value = f"={P}6*(1+Assumptions!$B$13)"
            ws.cell(row=10, column=col).value = f"={P}10*(1+Assumptions!$B$27)"
            ws.cell(row=11, column=col).value = f"={P}11*(1+Assumptions!$B$27)"
            ws.cell(row=12, column=col).value = f"={P}12*(1+Assumptions!$B$27)"
            ws.cell(row=13, column=col).value = f"={P}13*(1+Assumptions!$B$27)"
            ws.cell(row=15, column=col).value = f"={P}15*(1+Assumptions!$B$27)"
            ws.cell(row=16, column=col).value = f"={P}16*(1+Assumptions!$B$27)"
            ws.cell(row=17, column=col).value = f"={P}17*(1+Assumptions!$B$27)"

        # Same formula every year:
        ws.cell(row=5,  column=col).value = f"=-{L}3*Assumptions!$B$16"        # Concessions
        ws.cell(row=14, column=col).value = f"=-{L}7*Assumptions!$B$23"        # Mgmt fee % EGI
        ws.cell(row=7,  column=col).value = f"={L}3+{L}4+{L}5+{L}6"           # EGI
        ws.cell(row=19, column=col).value = f"=SUM({L}10:{L}17)"               # Total OpEx
        ws.cell(row=22, column=col).value = f"={L}7+{L}19"                     # NOI
        ws.cell(row=23, column=col).value = f'=IF({L}7<>0,{L}22/{L}7,"")'     # NOI Margin

    return cashflows


# ===========================================================================
# TAB 5 -- DEBT & RETURNS
# ===========================================================================
def build_debt_returns(wb: openpyxl.Workbook, asmp: dict,
                       cashflows: list[dict]) -> tuple[list[float], float, float]:
    """Build debt schedule and levered cashflows.
    Returns (levered_cashflows, equity_invested, exit_proceeds)."""
    ws = wb.create_sheet("Debt & Returns")
    ws.sheet_view.showGridLines = False
    _apply_print_setup(ws)

    FMT = "$#,##0"
    years = list(range(1, HOLD_YEARS + 1))
    headers = ["Item"] + [f"Year {y}" for y in years]
    _header_row(ws, 1, headers)
    _row_height(ws, 1, 22)
    _freeze(ws, "B2")

    _col_width(ws, 1, 36)
    for c in range(2, HOLD_YEARS + 3):
        _col_width(ws, c, 15)

    def section(row, title):
        _section_bar(ws, row, title, num_cols=HOLD_YEARS + 1, start_col=1)

    def data_row(row, label, values, fmt=FMT, bold=False):
        fill = TOTAL_FILL if bold else CALC_FILL
        _cell(ws, row, 1, label, fill=fill, font=BOLD_FONT if bold else LABEL_FONT)
        for i, v in enumerate(values):
            _cell(ws, row, i + 2, v, fill=fill, fmt=fmt, bold=bold)
        _row_height(ws, row, 18)

    # -- Loan sizing ----------------------------------------------------------
    price  = asmp.get("purchase_price")
    ltv    = asmp.get("ltv", 0.65)
    rate   = asmp.get("interest_rate")
    n_am   = asmp.get("amortization", 30)
    io_yrs = asmp.get("io_period", 0)

    loan_amount = (price * ltv) if price else None
    equity      = (price - loan_amount) if (price and loan_amount) else None

    section(2, "LOAN SIZING")
    _cell(ws, 3, 1, "Purchase Price",   fill=CALC_FILL, font=LABEL_FONT)
    _cell(ws, 3, 2, price,              fill=INPUT_FILL, fmt=FMT, missing_if_none=True)
    _cell(ws, 4, 1, "LTV",             fill=CALC_FILL, font=LABEL_FONT)
    _cell(ws, 4, 2, ltv,               fill=INPUT_FILL, fmt="0.00%")
    _cell(ws, 5, 1, "Loan Amount",     fill=CALC_FILL, font=BOLD_FONT, bold=True)
    _cell(ws, 5, 2, loan_amount,       fill=TOTAL_FILL, fmt=FMT, bold=True, missing_if_none=True)
    _cell(ws, 6, 1, "Equity Required", fill=CALC_FILL, font=BOLD_FONT, bold=True)
    _cell(ws, 6, 2, equity,            fill=TOTAL_FILL, fmt=FMT, bold=True, missing_if_none=True)
    _cell(ws, 7, 1, "Interest Rate",   fill=CALC_FILL, font=LABEL_FONT)
    _cell(ws, 7, 2, rate,              fill=INPUT_FILL, fmt="0.000%", missing_if_none=True)
    for r in range(3, 8):
        _row_height(ws, r, 18)

    # -- Annual debt service --------------------------------------------------
    def annual_payment(r, am, loan):
        """Full amortizing annual debt service."""
        if not (r and am and loan):
            return None
        r_m   = r / 12
        n_m   = am * 12
        pmt_m = loan * r_m / (1 - (1 + r_m) ** (-n_m))
        return pmt_m * 12

    ds_total       = []
    interest_pmts  = []
    principal_pmts = []
    loan_balances  = [loan_amount]

    for y in years:
        if not (rate and loan_amount):
            ds_total.append(None)
            interest_pmts.append(None)
            principal_pmts.append(None)
            loan_balances.append(None)
            continue

        if y <= io_yrs:
            interest  = loan_amount * rate
            principal = 0.0
            ds        = interest
        else:
            full_ds = annual_payment(rate, n_am, loan_amount)
            if full_ds is None:
                ds_total.append(None)
                interest_pmts.append(None)
                principal_pmts.append(None)
                loan_balances.append(None)
                continue
            bal       = loan_balances[-1] or loan_amount
            interest  = bal * rate
            principal = full_ds - interest
            ds        = full_ds

        ds_total.append(-ds)
        interest_pmts.append(-interest)
        principal_pmts.append(-principal)
        loan_balances.append((loan_balances[-1] or loan_amount) - principal)

    section(9, "DEBT SERVICE")
    data_row(10, "  Interest",         interest_pmts,  FMT)
    data_row(11, "  Principal",        principal_pmts, FMT)
    data_row(12, "Total Debt Service", ds_total,       FMT, bold=True)

    # -- Levered cashflows ----------------------------------------------------
    noi_list = [cf["noi"] for cf in cashflows]

    levered = []
    for y_idx in range(len(years)):
        noi = noi_list[y_idx]
        ds  = ds_total[y_idx]
        if noi is not None and ds is not None:
            levered.append(noi + ds)
        else:
            levered.append(None)

    # DSCR and Debt Yield
    dscr_list = []
    for y_idx in range(len(years)):
        noi = noi_list[y_idx]
        ds  = ds_total[y_idx]
        if noi is not None and ds is not None and ds != 0:
            dscr_list.append(noi / abs(ds))
        else:
            dscr_list.append(None)

    debt_yield_list = []
    for y_idx in range(len(years)):
        noi = noi_list[y_idx]
        if noi is not None and loan_amount:
            debt_yield_list.append(noi / loan_amount)
        else:
            debt_yield_list.append(None)

    section(14, "LEVERED CASHFLOWS")
    data_row(15, "NOI",                         noi_list, FMT)
    data_row(16, "Debt Service",                ds_total, FMT)
    data_row(17, "Levered Cash Flow (pre-tax)", levered,  FMT, bold=True)

    # DSCR row
    _cell(ws, 18, 1, "DSCR", fill=CALC_FILL, font=LABEL_FONT)
    for i, v in enumerate(dscr_list):
        _cell(ws, 18, i + 2, v, fill=CALC_FILL, fmt='0.00"x"')
    _row_height(ws, 18, 18)

    # Debt Yield row
    _cell(ws, 19, 1, "Debt Yield", fill=CALC_FILL, font=LABEL_FONT)
    for i, v in enumerate(debt_yield_list):
        _cell(ws, 19, i + 2, v, fill=CALC_FILL, fmt="0.00%")
    _row_height(ws, 19, 18)

    # -- Cash-on-cash ---------------------------------------------------------
    coc = []
    for lev in levered:
        if lev is not None and equity:
            coc.append(lev / equity)
        else:
            coc.append(None)

    section(21, "RETURNS")
    data_row(22, "Cash-on-Cash Return", coc, "0.0%")

    # -- Exit / reversion -----------------------------------------------------
    exit_cap   = asmp.get("exit_cap")
    sell_costs = asmp.get("selling_costs", 0.02)
    noi_exit   = noi_list[-1]

    if isinstance(exit_cap, (int, float)) and exit_cap and noi_exit:
        gross_sale     = noi_exit / exit_cap
        net_sale       = gross_sale * (1 - sell_costs)
        remaining_loan = loan_balances[-1] or 0.0
        exit_proceeds  = net_sale - remaining_loan
    else:
        gross_sale    = None
        net_sale      = None
        exit_proceeds = None

    section(24, "EXIT / REVERSION (Year 10)")
    _cell(ws, 25, 1, "Exit Cap Rate",          fill=CALC_FILL, font=LABEL_FONT)
    _cell(ws, 25, 2, exit_cap,                 fill=INPUT_FILL, fmt="0.00%", missing_if_none=True)
    _cell(ws, 26, 1, "Gross Sale Price",        fill=CALC_FILL, font=BOLD_FONT, bold=True)
    _cell(ws, 26, 2, gross_sale,                fill=TOTAL_FILL, fmt=FMT, bold=True, missing_if_none=exit_cap is None)
    _cell(ws, 27, 1, "Selling Costs",           fill=CALC_FILL, font=LABEL_FONT)
    _cell(ws, 27, 2, sell_costs,                fill=INPUT_FILL, fmt="0.00%")
    _cell(ws, 28, 1, "Net Sale Proceeds",       fill=CALC_FILL, font=BOLD_FONT, bold=True)
    _cell(ws, 28, 2, net_sale,                  fill=TOTAL_FILL, fmt=FMT, bold=True, missing_if_none=exit_cap is None)
    _cell(ws, 29, 1, "Remaining Loan Balance",  fill=CALC_FILL, font=LABEL_FONT)
    _cell(ws, 29, 2, -loan_balances[-1] if loan_balances[-1] else None, fill=CALC_FILL, fmt=FMT)
    _cell(ws, 30, 1, "Net Proceeds to Equity",  fill=CALC_FILL, font=BOLD_FONT, bold=True)
    _cell(ws, 30, 2, exit_proceeds,             fill=TOTAL_FILL, fmt=FMT, bold=True, missing_if_none=exit_cap is None)
    for r in range(25, 31):
        _row_height(ws, r, 18)

    # -------------------------------------------------------------------------
    # Formula linkage -- Loan Sizing (rows 3-7, col B)
    # -------------------------------------------------------------------------
    ws.cell(row=3, column=2).value = "=Assumptions!$B$3"
    ws.cell(row=4, column=2).value = "=Assumptions!$B$29"
    ws.cell(row=5, column=2).value = "=B3*B4"
    ws.cell(row=6, column=2).value = "=B3-B5"
    ws.cell(row=7, column=2).value = "=Assumptions!$B$30"

    # -------------------------------------------------------------------------
    # Loan Balance Tracking row (row 33) -- beginning-of-year balance per year.
    # Used by interest and exit formulas below.
    # -------------------------------------------------------------------------
    BAL_ROW = 33
    _section_bar(ws, 32, "LOAN BALANCE TRACKING", num_cols=HOLD_YEARS + 1, start_col=1)
    _cell(ws, BAL_ROW, 1, "Beginning Loan Balance", fill=CALC_FILL, font=LABEL_FONT)
    for y in years:
        col = y + 1
        c = ws.cell(row=BAL_ROW, column=col)
        if y == 1:
            c.value = "=$B$5"
        else:
            P = get_column_letter(y)
            c.value = f"={P}{BAL_ROW}+{P}11"   # prior balance + prior principal (negative)
        c.number_format = "$#,##0"
        c.fill   = CALC_FILL
        c.font   = REG_FONT
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="right", vertical="center")
    _row_height(ws, BAL_ROW, 18)

    # -------------------------------------------------------------------------
    # Formula linkage -- Debt Service, Levered CFs, Returns (per year)
    # -------------------------------------------------------------------------
    for y in years:
        col = y + 1
        L   = get_column_letter(col)

        # Interest: IO years = loan × rate; amortizing = beginning balance × rate
        ws.cell(row=10, column=col).value = (
            f"=IF({y}<=Assumptions!$B$33,"
            f"-$B$5*Assumptions!$B$30,"
            f"-{L}{BAL_ROW}*Assumptions!$B$30)"
        )
        # Total DS: IO years = interest only; amortizing = PMT
        ws.cell(row=12, column=col).value = (
            f"=IF({y}<=Assumptions!$B$33,"
            f"{L}10,"
            f"-PMT(Assumptions!$B$30/12,Assumptions!$B$31*12,-$B$5)*12)"
        )
        # Principal = Total DS - Interest
        ws.cell(row=11, column=col).value = f"={L}12-{L}10"

        # Levered CFs section references
        ws.cell(row=15, column=col).value = f"='Income & Expenses'!{L}22"   # NOI
        ws.cell(row=16, column=col).value = f"={L}12"                        # DS (= row 12)
        ws.cell(row=17, column=col).value = f"={L}15+{L}16"                  # Levered CF

        # DSCR = NOI / |DS|
        ws.cell(row=18, column=col).value = f'=IF({L}16<>0,-{L}15/{L}16,"")'
        # Debt Yield = NOI / Loan
        ws.cell(row=19, column=col).value = f'=IF($B$5<>0,{L}15/$B$5,"")'
        # Cash-on-Cash = Levered CF / Equity
        ws.cell(row=22, column=col).value = f'=IF($B$6<>0,{L}17/$B$6,"")'

    # -------------------------------------------------------------------------
    # Formula linkage -- Exit / Reversion (col B only, single-point values)
    # -------------------------------------------------------------------------
    last_col = get_column_letter(HOLD_YEARS + 1)   # "K" for 10-year hold

    # Exit cap references Assumptions!B9
    ws.cell(row=25, column=2).value = (
        '=IF(ISNUMBER(Assumptions!$B$9),Assumptions!$B$9,"")'
    )
    # Gross Sale = final-year NOI / exit cap
    ws.cell(row=26, column=2).value = (
        f"=IF(ISNUMBER(B25),'Income & Expenses'!${last_col}$22/B25,\"\")"
    )
    # Selling Costs references Assumptions!B10
    ws.cell(row=27, column=2).value = "=Assumptions!$B$10"
    # Net Sale = Gross × (1 - selling costs)
    ws.cell(row=28, column=2).value = '=IF(ISNUMBER(B26),B26*(1-B27),"")'
    # Remaining loan balance = end-of-hold (last year beginning bal + last year principal)
    ws.cell(row=29, column=2).value = f"=-({last_col}{BAL_ROW}+{last_col}11)"
    # Net proceeds to equity = Net Sale + (negative) Loan Balance
    ws.cell(row=30, column=2).value = '=IF(ISNUMBER(B28),B28+B29,"")'

    return levered, equity or 0.0, exit_proceeds or 0.0


# ===========================================================================
# TAB 6 -- WATERFALL
# ===========================================================================
def build_waterfall(wb: openpyxl.Workbook, asmp: dict,
                    levered: list[float], equity: float,
                    exit_proceeds: float) -> dict:
    """Calculate waterfall distributions. Returns metrics dict."""
    ws = wb.create_sheet("Waterfall")
    ws.sheet_view.showGridLines = False
    _apply_print_setup(ws)

    _col_width(ws, 1, 38)
    for c in range(2, HOLD_YEARS + 4):
        _col_width(ws, c, 15)

    lp_pct    = asmp.get("lp_pct",      0.90)
    gp_pct    = asmp.get("gp_pct",      0.10)
    pref      = asmp.get("pref_return", 0.08)
    t1_lp     = asmp.get("tier1_lp",    0.70)
    t1_hurdle = asmp.get("tier1_hurdle",0.12)
    t2_lp     = asmp.get("tier2_lp",    0.60)
    t2_hurdle = asmp.get("tier2_hurdle",0.15)
    t3_lp     = asmp.get("tier3_lp",    0.50)

    lp_equity = equity * lp_pct
    gp_equity = equity * gp_pct

    years  = list(range(1, HOLD_YEARS + 1))
    yr_cols = [f"Year {y}" for y in years] + ["Exit", "Total"]

    _header_row(ws, 1, ["Distribution Layer"] + yr_cols)
    _row_height(ws, 1, 22)
    _freeze(ws, "B2")

    FMT = "$#,##0"

    def section(row, title):
        end_col = HOLD_YEARS + 3
        ws.merge_cells(
            start_row=row, start_column=1,
            end_row=row,   end_column=end_col
        )
        c = ws.cell(row=row, column=1)
        c.value = title
        c.fill  = BLUE_FILL
        c.font  = SECTION_FONT
        c.alignment = Alignment(horizontal="left", vertical="center")
        for col in range(1, end_col + 1):
            ws.cell(row=row, column=col).fill   = BLUE_FILL
            ws.cell(row=row, column=col).border = THIN_BORDER
        _row_height(ws, row, 20)

    def data_row(row, label, yr_vals, exit_val, total, fmt=FMT, bold=False):
        fill = TOTAL_FILL if bold else CALC_FILL
        _cell(ws, row, 1, label, fill=fill, font=BOLD_FONT if bold else LABEL_FONT)
        for i, v in enumerate(yr_vals):
            _cell(ws, row, i + 2, v, fill=fill, fmt=fmt, bold=bold)
        _cell(ws, row, HOLD_YEARS + 2, exit_val, fill=fill, fmt=fmt, bold=bold)
        _cell(ws, row, HOLD_YEARS + 3, total,     fill=fill, fmt=fmt, bold=bold)
        _row_height(ws, row, 18)

    # -- Cashflow available for distribution ----------------------------------
    total_distributable = [lev for lev in levered]
    exit_distributable  = exit_proceeds

    section(2, "DISTRIBUTABLE CASH FLOWS")
    data_row(3, "Levered Operating CF", total_distributable,
             exit_distributable,
             (sum(v for v in total_distributable if v) or 0.0) + (exit_distributable or 0.0))

    # -- Tier 1: Return of Capital --------------------------------------------
    section(5, "TIER 1 -- Return of Capital (Pro Rata by Contribution)")

    remaining_pool = [v for v in total_distributable]
    remaining_exit = exit_distributable

    lp_roc_yr = [0.0] * HOLD_YEARS
    gp_roc_yr = [0.0] * HOLD_YEARS
    lp_roc_exit = gp_roc_exit = 0.0

    lp_capital_remaining = lp_equity
    gp_capital_remaining = gp_equity

    for i, cf in enumerate(remaining_pool):
        if cf and cf > 0 and (lp_capital_remaining + gp_capital_remaining) > 0:
            lp_share  = cf * lp_pct
            gp_share  = cf * gp_pct
            lp_roc    = min(lp_share, lp_capital_remaining)
            gp_roc    = min(gp_share, gp_capital_remaining)
            total_roc = lp_roc + gp_roc
            lp_roc_yr[i] = lp_roc
            gp_roc_yr[i] = gp_roc
            lp_capital_remaining -= lp_roc
            gp_capital_remaining -= gp_roc
            remaining_pool[i]    = cf - total_roc

    if remaining_exit and remaining_exit > 0:
        lp_roc_exit = min(remaining_exit * lp_pct, lp_capital_remaining)
        gp_roc_exit = min(remaining_exit * gp_pct, gp_capital_remaining)
        remaining_exit -= (lp_roc_exit + gp_roc_exit)

    data_row(6, "LP -- Return of Capital", lp_roc_yr, lp_roc_exit,
             sum(lp_roc_yr) + lp_roc_exit)
    data_row(7, "GP -- Return of Capital", gp_roc_yr, gp_roc_exit,
             sum(gp_roc_yr) + gp_roc_exit)

    # -- Tier 2: Preferred Return (LP first, compounding) --------------------
    section(9, "TIER 2 -- Preferred Return (LP, Cumulative Compounding)")

    lp_pref_yr      = [0.0] * HOLD_YEARS
    lp_pref_exit    = 0.0
    lp_pref_accrued = 0.0

    for i in range(HOLD_YEARS):
        lp_pref_accrued = lp_pref_accrued * (1 + pref) + lp_equity * pref
        cf = remaining_pool[i]
        if cf and cf > 0:
            paid = min(cf, lp_pref_accrued)
            lp_pref_yr[i]    = paid
            lp_pref_accrued -= paid
            remaining_pool[i] = cf - paid

    if remaining_exit and remaining_exit > 0:
        paid_exit        = min(remaining_exit, lp_pref_accrued)
        lp_pref_exit     = paid_exit
        lp_pref_accrued -= paid_exit
        remaining_exit  -= paid_exit

    data_row(10, "LP Preferred Return (paid)", lp_pref_yr, lp_pref_exit,
             sum(lp_pref_yr) + lp_pref_exit)

    # -- Tiers 3/4/5: Promote splits ------------------------------------------
    section(12, "TIER 3/4/5 -- Promote Splits (above Pref Return)")

    lp_promote_yr   = [0.0] * HOLD_YEARS
    gp_promote_yr   = [0.0] * HOLD_YEARS
    lp_promote_exit = gp_promote_exit = 0.0

    for i in range(HOLD_YEARS):
        cf = remaining_pool[i]
        if cf and cf > 0:
            lp_promote_yr[i] = cf * t1_lp
            gp_promote_yr[i] = cf * (1 - t1_lp)
            remaining_pool[i] = 0.0

    if remaining_exit and remaining_exit > 0:
        lp_promote_exit = remaining_exit * t1_lp
        gp_promote_exit = remaining_exit * (1 - t1_lp)
        remaining_exit  = 0.0

    data_row(13, f"LP Share ({t1_lp:.0%}/{(1 - t1_lp):.0%})", lp_promote_yr,
             lp_promote_exit, sum(lp_promote_yr) + lp_promote_exit)
    data_row(14, "GP Promote", gp_promote_yr,
             gp_promote_exit, sum(gp_promote_yr) + gp_promote_exit)

    # -- Summary --------------------------------------------------------------
    section(16, "SUMMARY")

    lp_total_yr = [lp_roc_yr[i] + lp_pref_yr[i] + lp_promote_yr[i]
                   for i in range(HOLD_YEARS)]
    gp_total_yr = [gp_roc_yr[i] + gp_promote_yr[i]
                   for i in range(HOLD_YEARS)]

    lp_total_exit  = lp_roc_exit + lp_pref_exit + lp_promote_exit
    gp_total_exit  = gp_roc_exit + gp_promote_exit

    lp_grand_total = sum(lp_total_yr) + lp_total_exit
    gp_grand_total = sum(gp_total_yr) + gp_total_exit

    data_row(17, "LP Total Distributions", lp_total_yr, lp_total_exit, lp_grand_total, bold=True)
    data_row(18, "GP Total Distributions", gp_total_yr, gp_total_exit, gp_grand_total, bold=True)

    # -- IRR and Multiple calculations ----------------------------------------
    def xirr(cashflows_in: list[float]) -> float | None:
        """Simple annual IRR via Newton's method."""
        if not cashflows_in or len(cashflows_in) < 2:
            return None
        try:
            guess = 0.10
            for _ in range(200):
                npv  = sum(cf / (1 + guess) ** t for t, cf in enumerate(cashflows_in))
                dnpv = sum(-t * cf / (1 + guess) ** (t + 1) for t, cf in enumerate(cashflows_in))
                if abs(dnpv) < 1e-10:
                    break
                guess -= npv / dnpv
                if guess <= -1:
                    return None
            return guess if abs(npv) < 1.0 else None
        except Exception:
            return None

    lp_cf_series = [-lp_equity] + lp_total_yr[:-1] + [lp_total_yr[-1] + lp_total_exit]
    gp_cf_series = [-gp_equity] + gp_total_yr[:-1] + [gp_total_yr[-1] + gp_total_exit]

    lp_irr      = xirr(lp_cf_series)
    gp_irr      = xirr(gp_cf_series)
    lp_multiple = (lp_grand_total / lp_equity) if lp_equity else None
    gp_multiple = (gp_grand_total / gp_equity) if gp_equity else None

    # -- IRR/Multiple summary box in top-right --------------------------------
    # Columns HOLD_YEARS+4 through HOLD_YEARS+6
    box_col_label = HOLD_YEARS + 4
    box_col_val   = HOLD_YEARS + 5

    _col_width(ws, box_col_label, 20)
    _col_width(ws, box_col_val,   14)

    # Box header
    ws.merge_cells(
        start_row=1, start_column=box_col_label,
        end_row=1,   end_column=box_col_val
    )
    bh = ws.cell(row=1, column=box_col_label)
    bh.value = "RETURNS SUMMARY"
    bh.fill  = NAVY_FILL
    bh.font  = NAVY_FONT
    bh.alignment = Alignment(horizontal="center", vertical="center")

    summary_items = [
        (2, "LP IRR",             lp_irr,      "0.00%"),
        (3, "LP Multiple",        lp_multiple, '0.00"x"'),
        (4, "GP IRR",             gp_irr,      "0.00%"),
        (5, "GP Multiple",        gp_multiple, '0.00"x"'),
        (6, "LP Equity Invested", lp_equity,   "$#,##0"),
        (7, "GP Equity Invested", gp_equity,   "$#,##0"),
    ]
    for box_row, label, val, fmt in summary_items:
        cl = ws.cell(row=box_row, column=box_col_label)
        cl.value = label
        cl.fill  = TOTAL_FILL
        cl.font  = LABEL_FONT
        cl.alignment = Alignment(horizontal="left", vertical="center")
        cl.border = THIN_BORDER

        cv = ws.cell(row=box_row, column=box_col_val)
        if val is None:
            cv.value = MISSING
            cv.fill  = MISSING_FILL
        else:
            cv.value = val
            cv.fill  = TOTAL_FILL
            cv.number_format = fmt
        cv.font  = VALUE_FONT
        cv.alignment = Alignment(horizontal="right", vertical="center")
        cv.border = THIN_BORDER
        _row_height(ws, box_row, 19)

    # -- Performance metrics table --------------------------------------------
    section(20, "PERFORMANCE METRICS")
    for r, label, value, fmt in [
        (21, "LP IRR",             lp_irr,      "0.00%"),
        (22, "GP IRR",             gp_irr,      "0.00%"),
        (23, "LP Equity Multiple", lp_multiple, '0.00"x"'),
        (24, "GP Equity Multiple", gp_multiple, '0.00"x"'),
        (25, "LP Equity Invested", lp_equity,   "$#,##0"),
        (26, "GP Equity Invested", gp_equity,   "$#,##0"),
    ]:
        _cell(ws, r, 1, label, fill=CALC_FILL, font=BOLD_FONT, bold=True)
        _cell(ws, r, 2, value, fill=TOTAL_FILL, fmt=fmt, bold=True,
              missing_if_none=(value is None))
        _row_height(ws, r, 18)

    avg_coc = (sum(v / equity for v in levered if v and equity)
               / len(levered)) if (equity and levered) else None

    # =========================================================================
    # FORMULA LINKAGE -- Waterfall distributions and metrics
    #
    # Column layout:  B=yr1 ... K=yr10  L=exit  M=total
    # Helper rows 31-37 track running state (capital, pref accrual, IRR series).
    # =========================================================================
    exit_col  = HOLD_YEARS + 2                   # col 12 → "L"
    total_col = HOLD_YEARS + 3                   # col 13 → "M"
    EC  = get_column_letter(exit_col)            # "L"
    TC  = get_column_letter(total_col)           # "M"
    LY  = get_column_letter(HOLD_YEARS + 1)      # last operating year col → "K"

    # Reusable expression fragments (no leading "=" so they compose into larger formulas)
    LP_EQ_EXPR = "'Debt & Returns'!$B$6*Assumptions!$B$35"
    GP_EQ_EXPR = "'Debt & Returns'!$B$6*Assumptions!$B$36"

    # Helper row indices
    HELP_LP_CAP   = 31   # LP capital remaining (beginning of year)
    HELP_GP_CAP   = 32   # GP capital remaining (beginning of year)
    HELP_POOL1    = 33   # pool remaining after Tier 1 (return of capital)
    HELP_PREF_ACC = 34   # LP pref accrued after annual compounding, before payment
    HELP_POOL2    = 35   # pool remaining after Tier 2 (preferred return)
    HELP_LP_IRR   = 36   # LP IRR cashflow series: col B=year0, C=year1 ...
    HELP_GP_IRR   = 37   # GP IRR cashflow series

    _section_bar(ws, 29, "FORMULA HELPER ROWS (internal)", num_cols=HOLD_YEARS + 3)
    for hr, lbl in [
        (HELP_LP_CAP,   "LP Capital Remaining (Beg of Year)"),
        (HELP_GP_CAP,   "GP Capital Remaining (Beg of Year)"),
        (HELP_POOL1,    "Pool After Tier 1"),
        (HELP_PREF_ACC, "LP Pref Accrued (After Accrual, Before Payment)"),
        (HELP_POOL2,    "Pool After Tier 2"),
        (HELP_LP_IRR,   "LP IRR CF Series  [Col B = Yr0, C = Yr1, ...]"),
        (HELP_GP_IRR,   "GP IRR CF Series  [Col B = Yr0, C = Yr1, ...]"),
    ]:
        _cell(ws, hr, 1, lbl, fill=ALT_FILL, font=NOTE_FONT)
        _row_height(ws, hr, 16)

    # -- Helper row formulas ---------------------------------------------------
    for y in years:
        col = y + 1
        L   = get_column_letter(col)
        P   = get_column_letter(col - 1)

        # LP / GP capital remaining at start of this year
        if y == 1:
            ws.cell(row=HELP_LP_CAP, column=col).value = f"={LP_EQ_EXPR}"
            ws.cell(row=HELP_GP_CAP, column=col).value = f"={GP_EQ_EXPR}"
        else:
            ws.cell(row=HELP_LP_CAP, column=col).value = f"=MAX({P}{HELP_LP_CAP}-{P}6,0)"
            ws.cell(row=HELP_GP_CAP, column=col).value = f"=MAX({P}{HELP_GP_CAP}-{P}7,0)"

        # Pool remaining after return-of-capital distributions
        ws.cell(row=HELP_POOL1, column=col).value = f"=MAX({L}3-{L}6-{L}7,0)"

        # LP preferred return accrued (compounds on unpaid balance + new accrual)
        if y == 1:
            ws.cell(row=HELP_PREF_ACC, column=col).value = (
                f"={LP_EQ_EXPR}*Assumptions!$B$37"
            )
        else:
            ws.cell(row=HELP_PREF_ACC, column=col).value = (
                f"=MAX({P}{HELP_PREF_ACC}-{P}10,0)"
                f"*(1+Assumptions!$B$37)"
                f"+{LP_EQ_EXPR}*Assumptions!$B$37"
            )

        # Pool remaining after preferred return
        ws.cell(row=HELP_POOL2, column=col).value = f"=MAX({L}{HELP_POOL1}-{L}10,0)"

        # Format helper cells
        for hr in [HELP_LP_CAP, HELP_GP_CAP, HELP_POOL1, HELP_PREF_ACC, HELP_POOL2]:
            c = ws.cell(row=hr, column=col)
            c.number_format = "$#,##0"
            c.fill      = ALT_FILL
            c.font      = NOTE_FONT
            c.border    = THIN_BORDER
            c.alignment = Alignment(horizontal="right", vertical="center")

    # -- Row 3: Distributable CF (from Debt & Returns levered CFs) ------------
    for y in years:
        L = get_column_letter(y + 1)
        ws.cell(row=3, column=y+1).value = f"='Debt & Returns'!{L}17"
    ws.cell(row=3, column=exit_col).value  = "='Debt & Returns'!$B$30"
    ws.cell(row=3, column=total_col).value = f"=SUM(B3:{EC}3)"

    # -- Row 6: LP Return of Capital ------------------------------------------
    for y in years:
        L = get_column_letter(y + 1)
        ws.cell(row=6, column=y+1).value = (
            f"=IF({L}3>0,MIN({L}3*Assumptions!$B$35,{L}{HELP_LP_CAP}),0)"
        )
    ws.cell(row=6, column=exit_col).value = (
        f"=IF({EC}3>0,MIN({EC}3*Assumptions!$B$35,"
        f"MAX({LY}{HELP_LP_CAP}-{LY}6,0)),0)"
    )
    ws.cell(row=6, column=total_col).value = f"=SUM(B6:{EC}6)"

    # -- Row 7: GP Return of Capital ------------------------------------------
    for y in years:
        L = get_column_letter(y + 1)
        ws.cell(row=7, column=y+1).value = (
            f"=IF({L}3>0,MIN({L}3*Assumptions!$B$36,{L}{HELP_GP_CAP}),0)"
        )
    ws.cell(row=7, column=exit_col).value = (
        f"=IF({EC}3>0,MIN({EC}3*Assumptions!$B$36,"
        f"MAX({LY}{HELP_GP_CAP}-{LY}7,0)),0)"
    )
    ws.cell(row=7, column=total_col).value = f"=SUM(B7:{EC}7)"

    # -- Row 10: LP Preferred Return ------------------------------------------
    for y in years:
        L = get_column_letter(y + 1)
        ws.cell(row=10, column=y+1).value = (
            f"=IF({L}{HELP_POOL1}>0,MIN({L}{HELP_POOL1},{L}{HELP_PREF_ACC}),0)"
        )
    # Exit: cap at unpaid pref balance remaining after 10 operating years
    ws.cell(row=10, column=exit_col).value = (
        f"=IF(MAX({EC}3-{EC}6-{EC}7,0)>0,"
        f"MIN(MAX({EC}3-{EC}6-{EC}7,0),"
        f"MAX({LY}{HELP_PREF_ACC}-{LY}10,0)),0)"
    )
    ws.cell(row=10, column=total_col).value = f"=SUM(B10:{EC}10)"

    # -- Rows 13/14: LP/GP Promote (above pref) -------------------------------
    exit_t2_remain = f"MAX(MAX({EC}3-{EC}6-{EC}7,0)-{EC}10,0)"
    for y in years:
        L = get_column_letter(y + 1)
        ws.cell(row=13, column=y+1).value = f"={L}{HELP_POOL2}*Assumptions!$B$38"
        ws.cell(row=14, column=y+1).value = f"={L}{HELP_POOL2}*(1-Assumptions!$B$38)"
    ws.cell(row=13, column=exit_col).value  = f"={exit_t2_remain}*Assumptions!$B$38"
    ws.cell(row=14, column=exit_col).value  = f"={exit_t2_remain}*(1-Assumptions!$B$38)"
    ws.cell(row=13, column=total_col).value = f"=SUM(B13:{EC}13)"
    ws.cell(row=14, column=total_col).value = f"=SUM(B14:{EC}14)"

    # -- Rows 17/18: Summary totals -------------------------------------------
    for y in years:
        L = get_column_letter(y + 1)
        ws.cell(row=17, column=y+1).value = f"={L}6+{L}10+{L}13"
        ws.cell(row=18, column=y+1).value = f"={L}7+{L}14"
    ws.cell(row=17, column=exit_col).value  = f"={EC}6+{EC}10+{EC}13"
    ws.cell(row=18, column=exit_col).value  = f"={EC}7+{EC}14"
    ws.cell(row=17, column=total_col).value = f"=SUM(B17:{EC}17)"
    ws.cell(row=18, column=total_col).value = f"=SUM(B18:{EC}18)"

    # -- IRR cashflow helper rows (year 0 in col B; years 1-10 offset +1) -----
    ws.cell(row=HELP_LP_IRR, column=2).value = f"=-({LP_EQ_EXPR})"
    ws.cell(row=HELP_GP_IRR, column=2).value = f"=-({GP_EQ_EXPR})"
    for hr in [HELP_LP_IRR, HELP_GP_IRR]:
        c = ws.cell(row=hr, column=2)
        c.number_format = "$#,##0"
        c.fill = ALT_FILL; c.font = NOTE_FONT
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="right", vertical="center")

    for y in years:
        L       = get_column_letter(y + 1)    # year y data column
        irr_col = y + 2                        # shifted +1 so year 0 fits in col B
        for hr, dist_row in [(HELP_LP_IRR, 17), (HELP_GP_IRR, 18)]:
            if y < HOLD_YEARS:
                ws.cell(row=hr, column=irr_col).value = f"={L}{dist_row}"
            else:
                # Combine final operating year + exit proceeds
                ws.cell(row=hr, column=irr_col).value = f"={L}{dist_row}+{EC}{dist_row}"
            c = ws.cell(row=hr, column=irr_col)
            c.number_format = "$#,##0"
            c.fill = ALT_FILL; c.font = NOTE_FONT
            c.border = THIN_BORDER
            c.alignment = Alignment(horizontal="right", vertical="center")

    irr_end_col = get_column_letter(HOLD_YEARS + 2)   # "L" for 10-yr hold

    # -- Performance Metrics (rows 21-26): Excel IRR() and multiples ----------
    ws.cell(row=21, column=2).value = (
        f"=IFERROR(IRR(B{HELP_LP_IRR}:{irr_end_col}{HELP_LP_IRR}),\"\")"
    )
    ws.cell(row=22, column=2).value = (
        f"=IFERROR(IRR(B{HELP_GP_IRR}:{irr_end_col}{HELP_GP_IRR}),\"\")"
    )
    ws.cell(row=23, column=2).value = (
        f"=IFERROR({TC}17/(-B{HELP_LP_IRR}),\"\")"
    )
    ws.cell(row=24, column=2).value = (
        f"=IFERROR({TC}18/(-B{HELP_GP_IRR}),\"\")"
    )
    ws.cell(row=25, column=2).value = f"=-B{HELP_LP_IRR}"
    ws.cell(row=26, column=2).value = f"=-B{HELP_GP_IRR}"

    # -- Summary box (top-right) references performance metric rows -----------
    ws.cell(row=2, column=box_col_val).value = "=B21"          # LP IRR
    ws.cell(row=3, column=box_col_val).value = "=B23"          # LP Multiple
    ws.cell(row=4, column=box_col_val).value = "=B22"          # GP IRR
    ws.cell(row=5, column=box_col_val).value = "=B24"          # GP Multiple
    ws.cell(row=6, column=box_col_val).value = f"=-B{HELP_LP_IRR}"   # LP Equity
    ws.cell(row=7, column=box_col_val).value = f"=-B{HELP_GP_IRR}"   # GP Equity

    return {
        "lp_irr":     lp_irr,
        "gp_irr":     gp_irr,
        "lp_multiple": lp_multiple,
        "gp_multiple": gp_multiple,
        "avg_coc":    avg_coc,
    }


# ===========================================================================
# TAB 7 -- SENSITIVITY
# ===========================================================================
def build_sensitivity(wb: openpyxl.Workbook, asmp: dict,
                      cashflows: list[dict]) -> None:
    ws = wb.create_sheet("Sensitivity")
    ws.sheet_view.showGridLines = False
    _apply_print_setup(ws)

    _col_width(ws, 1, 20)
    for c in range(2, 9):
        _col_width(ws, c, 14)

    lp_pct = asmp.get("lp_pct", 0.90)
    gp_pct = asmp.get("gp_pct", 0.10)
    equity = asmp.get("equity", 0)
    lp_eq  = equity * lp_pct if equity else None
    gp_eq  = equity * gp_pct if equity else None

    noi_list = [cf["noi"] for cf in cashflows]
    sell_c   = asmp.get("selling_costs", 0.02)

    exit_caps    = [0.04, 0.045, 0.05, 0.055, 0.06, 0.065, 0.07]
    rent_growths = [0.01, 0.02, 0.03, 0.04, 0.05]

    def compute_lp_irr(exit_cap, rent_growth):
        """Simplified LP IRR for sensitivity -- rebuilds levered CFs."""
        if not (lp_eq and equity and asmp.get("interest_rate")):
            return None
        try:
            rate   = asmp["interest_rate"]
            loan   = equity / (1 - asmp.get("ltv", 0.65)) * asmp.get("ltv", 0.65)
            gpr_y1 = asmp.get("gpr_y1")
            if not gpr_y1:
                return None
            vac       = asmp.get("vacancy",      0.05)
            con       = asmp.get("concession",   0.005)
            mgmt      = asmp.get("mgmt_fee_pct", 0.05)
            eg        = asmp.get("exp_growth",   0.025)
            fixed_exp_y1 = sum(asmp.get(k, 0) or 0 for k in
                               ["taxes", "insurance", "utilities", "maintenance",
                                "payroll", "admin", "other_exp"])

            lp_dist = []
            for y in range(1, HOLD_YEARS + 1):
                gpr = gpr_y1 * (1 + rent_growth) ** (y - 1)
                egi = gpr * (1 - vac - con)
                exp = fixed_exp_y1 * (1 + eg) ** (y - 1) + egi * mgmt
                noi = egi - exp
                ds  = loan * rate  # simplified IO-style
                lev = noi - ds
                lp_dist.append(lev * lp_pct)

            noi_exit = noi_list[-1]
            if not (noi_exit and isinstance(exit_cap, (int, float)) and exit_cap):
                return None
            gross_exit = noi_exit * (1 + rent_growth) ** (HOLD_YEARS - 1) / exit_cap
            net_exit   = gross_exit * (1 - sell_c) - loan
            lp_exit    = net_exit * lp_pct

            series = [-lp_eq] + lp_dist[:-1] + [lp_dist[-1] + lp_exit]

            guess = 0.10
            for _ in range(200):
                npv  = sum(cf / (1 + guess) ** t for t, cf in enumerate(series))
                dnpv = sum(-t * cf / (1 + guess) ** (t + 1) for t, cf in enumerate(series))
                if abs(dnpv) < 1e-10:
                    break
                guess -= npv / dnpv
                if guess <= -1:
                    return None
            return guess
        except Exception:
            return None

    def compute_gp_promote(exit_cap, hold_years):
        """Simplified GP promote vs hold period and exit cap."""
        if not (equity and asmp.get("interest_rate") and asmp.get("gpr_y1")):
            return None
        # Guard: exit_cap must be a real number before dividing
        if not (isinstance(exit_cap, (int, float)) and exit_cap):
            return None
        try:
            rate    = asmp["interest_rate"]
            loan    = equity / (1 - asmp.get("ltv", 0.65)) * asmp.get("ltv", 0.65)
            gpr_y1  = asmp["gpr_y1"]
            rg      = asmp.get("rent_growth",  0.03)
            vac     = asmp.get("vacancy",      0.05)
            con     = asmp.get("concession",   0.005)
            mgmt    = asmp.get("mgmt_fee_pct", 0.05)
            eg      = asmp.get("exp_growth",   0.025)
            fixed_y1 = sum(asmp.get(k, 0) or 0 for k in
                           ["taxes", "insurance", "utilities", "maintenance",
                            "payroll", "admin", "other_exp"])
            pref    = asmp.get("pref_return", 0.08)
            t1_lp   = asmp.get("tier1_lp",    0.70)
            lp_eq2  = equity * lp_pct

            cumulative_lev_gp = 0.0
            pref_accrued      = 0.0

            for y in range(1, hold_years + 1):
                gpr = gpr_y1 * (1 + rg) ** (y - 1)
                egi = gpr * (1 - vac - con)
                exp = fixed_y1 * (1 + eg) ** (y - 1) + egi * mgmt
                noi = egi - exp
                lev = noi - loan * rate
                pref_accrued = pref_accrued * (1 + pref) + lp_eq2 * pref
                lp_op  = lev * lp_pct
                gp_op  = lev * gp_pct
                pref_paid = min(lp_op, pref_accrued)
                pref_accrued -= pref_paid
                promote = max(0, lev - pref_paid) * (1 - t1_lp)
                cumulative_lev_gp += gp_op + promote

            # Exit
            noi_exit = gpr_y1 * (1 + rg) ** (hold_years - 1)
            egi_exit = noi_exit * (1 - vac - con)
            exp_exit = fixed_y1 * (1 + eg) ** (hold_years - 1) + egi_exit * mgmt
            noi_exit = egi_exit - exp_exit
            gross    = noi_exit / exit_cap
            net_exit = gross * (1 - sell_c) - loan
            total_exit_dist = net_exit
            exit_roc_lp     = min(total_exit_dist * lp_pct, lp_eq2)
            total_exit_dist -= (exit_roc_lp + min(total_exit_dist * gp_pct, equity * gp_pct))
            exit_pref       = min(total_exit_dist, pref_accrued)
            total_exit_dist -= exit_pref
            gp_exit_promote  = max(0, total_exit_dist) * (1 - t1_lp)
            return cumulative_lev_gp + gp_exit_promote
        except Exception:
            return None

    # -- Table 1: LP IRR vs Exit Cap + Rent Growth ----------------------------
    note1_row = 1
    ws.cell(row=note1_row, column=1).value = (
        "Table 1: LP IRR sensitivity to exit cap rate (rows) and rent growth (columns). "
        "Green = strong returns, red = underperformance."
    )
    ws.cell(row=note1_row, column=1).font  = NOTE_FONT
    ws.merge_cells(f"A{note1_row}:{get_column_letter(1 + len(rent_growths))}{note1_row}")
    _row_height(ws, note1_row, 28)

    t1_header_row = 2
    ws.cell(row=t1_header_row, column=1).value = "TABLE 1: LP IRR vs. Exit Cap Rate (rows) & Rent Growth (cols)"
    ws.cell(row=t1_header_row, column=1).font  = Font(name="Calibri", bold=True, size=11, color="1F3864")
    ws.merge_cells(f"A{t1_header_row}:{get_column_letter(1 + len(rent_growths))}{t1_header_row}")
    _row_height(ws, t1_header_row, 24)

    axis_row = 3
    ws.cell(row=axis_row, column=1).value = "Exit Cap  /  Rent Growth"
    ws.cell(row=axis_row, column=1).fill  = NAVY_FILL
    ws.cell(row=axis_row, column=1).font  = NAVY_FONT
    ws.cell(row=axis_row, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=axis_row, column=1).border = THIN_BORDER

    for j, rg in enumerate(rent_growths):
        c = ws.cell(row=axis_row, column=j + 2)
        c.value = rg
        c.fill  = NAVY_FILL
        c.font  = NAVY_FONT
        c.number_format = "0.0%"
        c.alignment = Alignment(horizontal="center")
        c.border = THIN_BORDER

    t1_data_start = axis_row + 1
    for i, ec in enumerate(exit_caps):
        r = t1_data_start + i
        row_hdr = ws.cell(row=r, column=1)
        row_hdr.value = ec
        row_hdr.number_format = "0.00%"
        row_hdr.fill  = BLUE_FILL
        row_hdr.font  = SECTION_FONT
        row_hdr.alignment = Alignment(horizontal="center")
        row_hdr.border = THIN_BORDER

        for j, rg in enumerate(rent_growths):
            irr = compute_lp_irr(ec, rg)
            c   = ws.cell(row=r, column=j + 2)
            if irr is None:
                c.value = MISSING
                c.fill  = MISSING_FILL
            else:
                c.value = irr
                c.number_format = "0.0%"
                c.fill  = CALC_FILL
            c.alignment = Alignment(horizontal="center")
            c.border = THIN_BORDER
        _row_height(ws, r, 18)

    # Apply 3-color scale to Table 1 data: red(5%) -> yellow(12%) -> green(20%)
    t1_data_end = t1_data_start + len(exit_caps) - 1
    t1_range = (
        f"B{t1_data_start}:{get_column_letter(1 + len(rent_growths))}{t1_data_end}"
    )
    color_scale_t1 = ColorScaleRule(
        start_type="num",  start_value=0.05,  start_color="FF0000",
        mid_type="num",    mid_value=0.12,    mid_color="FFFF00",
        end_type="num",    end_value=0.20,    end_color="00B050",
    )
    ws.conditional_formatting.add(t1_range, color_scale_t1)

    # -- Table 2: GP Promote vs Exit Cap + Hold Period ------------------------
    hold_periods = [5, 6, 7, 8, 9, 10]
    start_row    = t1_data_end + 3

    note2_row = start_row
    ws.cell(row=note2_row, column=1).value = (
        "Table 2: GP total promote dollars by exit cap rate (rows) and hold period (columns). "
        "Darker green = higher GP economics."
    )
    ws.cell(row=note2_row, column=1).font = NOTE_FONT
    ws.merge_cells(f"A{note2_row}:{get_column_letter(1 + len(hold_periods))}{note2_row}")
    _row_height(ws, note2_row, 28)

    t2_title_row = start_row + 1
    ws.cell(row=t2_title_row, column=1).value = "TABLE 2: GP Promote $ vs. Exit Cap Rate (rows) & Hold Period (cols)"
    ws.cell(row=t2_title_row, column=1).font  = Font(name="Calibri", bold=True, size=11, color="1F3864")
    ws.merge_cells(f"A{t2_title_row}:{get_column_letter(1 + len(hold_periods))}{t2_title_row}")
    _row_height(ws, t2_title_row, 24)

    hr2 = t2_title_row + 1
    ws.cell(row=hr2, column=1).value = "Exit Cap  /  Hold Period"
    ws.cell(row=hr2, column=1).fill  = NAVY_FILL
    ws.cell(row=hr2, column=1).font  = NAVY_FONT
    ws.cell(row=hr2, column=1).alignment = Alignment(horizontal="center")
    ws.cell(row=hr2, column=1).border = THIN_BORDER

    for j, hp in enumerate(hold_periods):
        c = ws.cell(row=hr2, column=j + 2)
        c.value = f"{hp} Yr"
        c.fill  = NAVY_FILL
        c.font  = NAVY_FONT
        c.alignment = Alignment(horizontal="center")
        c.border = THIN_BORDER

    t2_data_start = hr2 + 1
    for i, ec in enumerate(exit_caps):
        r = t2_data_start + i
        row_hdr = ws.cell(row=r, column=1)
        row_hdr.value = ec
        row_hdr.number_format = "0.00%"
        row_hdr.fill  = BLUE_FILL
        row_hdr.font  = SECTION_FONT
        row_hdr.alignment = Alignment(horizontal="center")
        row_hdr.border = THIN_BORDER

        for j, hp in enumerate(hold_periods):
            prom = compute_gp_promote(ec, hp)
            c    = ws.cell(row=r, column=j + 2)
            if prom is None:
                c.value = MISSING
                c.fill  = MISSING_FILL
            else:
                c.value = prom
                c.number_format = "$#,##0"
                c.fill  = CALC_FILL
            c.alignment = Alignment(horizontal="center")
            c.border = THIN_BORDER
        _row_height(ws, r, 18)

    # Apply 2-color scale to Table 2: white -> dark green
    t2_data_end = t2_data_start + len(exit_caps) - 1
    t2_range = (
        f"B{t2_data_start}:{get_column_letter(1 + len(hold_periods))}{t2_data_end}"
    )
    color_scale_t2 = ColorScaleRule(
        start_type="min", start_color="FFFFFF",
        end_type="max",   end_color="00B050",
    )
    ws.conditional_formatting.add(t2_range, color_scale_t2)


# ===========================================================================
# ENTRY POINT
# ===========================================================================
def build_excel_model(data: dict, output_path: Path) -> dict:
    """
    Build the complete Excel underwriting model.
    Returns metrics dict (LP IRR, GP IRR, etc.) for the Cover tab.
    """
    wb = openpyxl.Workbook()

    print("  Building Assumptions tab...")
    asmp = build_assumptions(wb, data)

    # Inject equity into asmp for sensitivity tab
    price = asmp.get("purchase_price") or 0.0
    loan  = price * (asmp.get("ltv") or 0.65)
    asmp["equity"] = price - loan

    print("  Building Unit Mix tab...")
    build_unit_mix(wb, data)

    print("  Building Income & Expenses tab...")
    cashflows = build_income_expenses(wb, asmp, noi_inplace=data.get("noi_inplace"))

    print("  Building Debt & Returns tab...")
    levered, equity, exit_proc = build_debt_returns(wb, asmp, cashflows)
    asmp["equity"] = equity  # update with actual

    print("  Building Waterfall tab...")
    metrics = build_waterfall(wb, asmp, levered, equity, exit_proc)

    print("  Building Sensitivity tab...")
    build_sensitivity(wb, asmp, cashflows)

    print("  Building Cover tab...")
    build_cover(wb, data, metrics)

    # Re-order sheets so Cover is first
    sheet_order = ["Cover", "Assumptions", "Unit Mix",
                   "Income & Expenses", "Debt & Returns",
                   "Waterfall", "Sensitivity"]
    for i, name in enumerate(sheet_order):
        if name in wb.sheetnames:
            wb.move_sheet(name, offset=wb.sheetnames.index(name) - i)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    print(f"  Saved to: {output_path}")

    return metrics
