"""
Phase 1: Workbook skeleton (15 sheets) + Assumptions sheet fully populated.
MidCap Industrial Corp — Integrated 3-Statement Financial Model
"""

import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
import datetime

# ── Colour palette ────────────────────────────────────────────────────────────
NAVY       = "1F3864"
DARK_BLUE  = "2F5496"
MID_BLUE   = "4472C4"
LIGHT_BLUE = "BDD7EE"
PALE_BLUE  = "DEEAF1"
GOLD       = "C9A84C"
GREEN      = "375623"
LIGHT_GREEN= "E2EFDA"
RED        = "C00000"
LIGHT_RED  = "FCE4D6"
GREY_DARK  = "595959"
GREY_MID   = "A6A6A6"
GREY_LIGHT = "D9D9D9"
GREY_BG    = "F2F2F2"
WHITE      = "FFFFFF"
YELLOW_IN  = "FFFF00"   # input cells

# ── Helper: fills / fonts / borders ──────────────────────────────────────────
def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, color=WHITE, size=11, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic,
                name="Calibri")

def border_thin():
    s = Side(style="thin", color="595959")
    return Border(left=s, right=s, top=s, bottom=s)

def border_bottom():
    s = Side(style="medium", color=NAVY)
    return Border(bottom=s)

def border_top_bottom():
    t = Side(style="medium", color=NAVY)
    return Border(top=t, bottom=t)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

# ── Section-header row helper ─────────────────────────────────────────────────
def section_header(ws, row, text, col_start=1, col_end=20,
                   bg=DARK_BLUE, fg=WHITE, bold=True, size=11):
    c = ws.cell(row=row, column=col_start, value=text)
    c.fill = fill(bg)
    c.font = font(bold=bold, color=fg, size=size)
    c.alignment = align("left")
    for col in range(col_start + 1, col_end + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = fill(bg)
    ws.row_dimensions[row].height = 16

# ── Label cell helper ─────────────────────────────────────────────────────────
def label(ws, row, col, text, bold=False, indent=0, color=GREY_DARK,
          bg=None, italic=False, size=10):
    c = ws.cell(row=row, column=col, value=text)
    c.font = Font(bold=bold, color=color, size=size, italic=italic,
                  name="Calibri")
    c.alignment = Alignment(horizontal="left", vertical="center",
                            indent=indent)
    if bg:
        c.fill = fill(bg)
    return c

# ── Input cell helper (yellow bg, dark text) ──────────────────────────────────
def inp(ws, row, col, value, fmt=None, bg=YELLOW_IN):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill(bg)
    c.font = Font(color="000000", size=10, name="Calibri")
    c.alignment = align("right")
    if fmt:
        c.number_format = fmt
    return c

# ── Value cell (calculated / display) ────────────────────────────────────────
def val(ws, row, col, value, fmt=None, bold=False, bg=None,
        color=GREY_DARK):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(bold=bold, color=color, size=10, name="Calibri")
    c.alignment = align("right")
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = fill(bg)
    return c

FMT_PCT   = "0.0%"
FMT_PCT2  = "0.00%"
FMT_X     = '0.0"x"'
FMT_MM    = '#,##0.0" MM"'
FMT_USD   = '#,##0.0'
FMT_INT   = '#,##0'
FMT_DAY   = '0" days"'

# ═══════════════════════════════════════════════════════════════════════════════
#  SHEET DEFINITIONS  (15 sheets)
# ═══════════════════════════════════════════════════════════════════════════════
SHEET_NAMES = [
    "Cover",
    "Assumptions",
    "Revenue Build",
    "Income Statement",
    "Balance Sheet",
    "Cash Flow",
    "Debt Schedule",
    "Working Capital",
    "Fixed Assets",
    "WACC",
    "DCF Valuation",
    "Sensitivity",
    "Scenario Summary",
    "Comparables",
    "Football Field",
]

# ═══════════════════════════════════════════════════════════════════════════════
def build_workbook():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)          # remove default Sheet

    sheets = {}
    for name in SHEET_NAMES:
        ws = wb.create_sheet(title=name)
        sheets[name] = ws
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.tabColor = NAVY if name == "Cover" else \
                                        MID_BLUE if name == "Assumptions" else \
                                        "4472C4"

    return wb, sheets

# ═══════════════════════════════════════════════════════════════════════════════
#  COVER SHEET
# ═══════════════════════════════════════════════════════════════════════════════
def build_cover(ws):
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 40
    ws.column_dimensions["C"].width = 30

    # Full background
    for r in range(1, 50):
        for c in range(1, 20):
            ws.cell(r, c).fill = fill(NAVY)

    # Title block
    ws.row_dimensions[6].height = 36
    t = ws.cell(6, 2, "MID-CAP INDUSTRIAL CORP")
    t.font = Font(bold=True, color=GOLD, size=28, name="Calibri")
    t.alignment = align("left", "center")

    ws.row_dimensions[7].height = 22
    s = ws.cell(7, 2, "Integrated 3-Statement Financial Model & DCF Valuation")
    s.font = Font(bold=False, color=WHITE, size=14, name="Calibri")
    s.alignment = align("left", "center")

    ws.row_dimensions[8].height = 4   # thin gold divider
    for c in range(2, 15):
        d = ws.cell(8, c)
        d.fill = fill(GOLD)

    # Meta table
    meta = [
        ("Model Version",    "1.0 — Phase 1 Build"),
        ("Date",             datetime.date.today().strftime("%B %d, %Y")),
        ("Analyst",          "Financial Modelling Team"),
        ("Base Year (A)",    "2024A"),
        ("Forecast Period",  "2025E – 2029E  (5 years)"),
        ("Currency",         "USD millions"),
        ("Scenarios",        "Base / Best / Worst"),
        ("Valuation Methods","DCF (WACC), EV/EBITDA Exit Multiple, Football Field"),
    ]
    for i, (k, v) in enumerate(meta):
        r = 11 + i
        ws.row_dimensions[r].height = 16
        lc = ws.cell(r, 2, k)
        lc.font = Font(bold=True, color=GREY_LIGHT, size=10, name="Calibri")
        lc.alignment = align("left")
        vc = ws.cell(r, 3, v)
        vc.font = Font(color=WHITE, size=10, name="Calibri")
        vc.alignment = align("left")

    # Sheet index
    ws.row_dimensions[22].height = 14
    hdr = ws.cell(22, 2, "SHEET INDEX")
    hdr.font = Font(bold=True, color=GOLD, size=11, name="Calibri")

    idx = [
        ("1",  "Cover",            "Title page and model index"),
        ("2",  "Assumptions",      "All model inputs and scenario switches"),
        ("3",  "Revenue Build",    "Detailed revenue build by scenario"),
        ("4",  "Income Statement", "P&L — 2024A through 2029E"),
        ("5",  "Balance Sheet",    "Assets, liabilities & equity"),
        ("6",  "Cash Flow",        "Indirect-method cash flow statement"),
        ("7",  "Debt Schedule",    "Term loan amortization & revolver"),
        ("8",  "Working Capital",  "AR / Inventory / AP day calculations"),
        ("9",  "Fixed Assets",     "PP&E roll-forward"),
        ("10", "WACC",             "Cost of equity, debt & blended WACC"),
        ("11", "DCF Valuation",    "5-year FCF + terminal value"),
        ("12", "Sensitivity",      "WACC × terminal-growth matrix"),
        ("13", "Scenario Summary", "Base / Best / Worst KPIs side-by-side"),
        ("14", "Comparables",      "EV/EBITDA comps table (placeholder)"),
        ("15", "Football Field",   "Valuation bridge chart"),
    ]
    for i, (num, name, desc) in enumerate(idx):
        r = 23 + i
        ws.row_dimensions[r].height = 14
        bg_c = PALE_BLUE if i % 2 == 0 else LIGHT_BLUE
        for c in range(2, 8):
            ws.cell(r, c).fill = fill(bg_c)
        ws.cell(r, 2, num).font  = Font(bold=True, color=DARK_BLUE, size=9, name="Calibri")
        ws.cell(r, 3, name).font = Font(bold=True, color=DARK_BLUE, size=9, name="Calibri")
        ws.cell(r, 3).alignment  = align("left")
        ws.cell(r, 5, desc).font = Font(color=GREY_DARK, size=9, name="Calibri")
        ws.cell(r, 5).alignment  = align("left")

# ═══════════════════════════════════════════════════════════════════════════════
#  ASSUMPTIONS SHEET
# ═══════════════════════════════════════════════════════════════════════════════
def build_assumptions(ws):
    # Column widths
    col_w = {
        "A": 3, "B": 38, "C": 14, "D": 14, "E": 14,
        "F": 3,  "G": 26, "H": 14,
    }
    for col, w in col_w.items():
        ws.column_dimensions[col].width = w

    # ── Title row ──────────────────────────────────────────────────────────────
    ws.row_dimensions[1].height = 6
    ws.row_dimensions[2].height = 28
    t = ws.cell(2, 2, "ASSUMPTIONS — MID-CAP INDUSTRIAL CORP")
    t.font = Font(bold=True, color=NAVY, size=16, name="Calibri")
    t.alignment = align("left", "center")

    ws.row_dimensions[3].height = 4
    for c in range(2, 9):
        ws.cell(3, c).fill = fill(NAVY)

    ws.row_dimensions[4].height = 14
    sub = ws.cell(4, 2, "All monetary values in USD millions unless noted  |  Yellow cells are inputs  |  Scenario switch in cell H6")
    sub.font = Font(italic=True, color=GREY_DARK, size=9, name="Calibri")

    # ── Scenario switch ────────────────────────────────────────────────────────
    ws.row_dimensions[5].height = 8
    ws.row_dimensions[6].height = 22
    sc_lbl = ws.cell(6, 2, "ACTIVE SCENARIO")
    sc_lbl.font = Font(bold=True, color=NAVY, size=12, name="Calibri")
    sc_lbl.alignment = align("left", "center")

    ws.cell(6, 7, "Select Scenario →")
    ws.cell(6, 7).font = Font(bold=True, color=DARK_BLUE, size=10, name="Calibri")
    ws.cell(6, 7).alignment = align("right", "center")

    sw = inp(ws, 6, 8, "Base", bg="FFF2CC")  # named range later
    sw.font = Font(bold=True, color=DARK_BLUE, size=12, name="Calibri")
    sw.alignment = align("center", "center")
    sw.border = border_thin()

    note = ws.cell(6, 9, '← Type: "Base" / "Best" / "Worst"')
    note.font = Font(italic=True, color=RED, size=9, name="Calibri")
    note.alignment = align("left", "center")

    # ── Column headers shared ──────────────────────────────────────────────────
    def col_headers(row, labels, cols, bg=DARK_BLUE):
        ws.row_dimensions[row].height = 16
        for col, lbl in zip(cols, labels):
            c = ws.cell(row, col, lbl)
            c.fill = fill(bg)
            c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
            c.alignment = align("center")

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 1 — REVENUE & MARGIN ASSUMPTIONS
    # ═══════════════════════════════════════════════════════════════════════════
    r = 8
    section_header(ws, r, "1.  REVENUE & MARGIN ASSUMPTIONS",
                   col_start=2, col_end=9, bg=NAVY)

    r = 9
    col_headers(r, ["", "Base", "Best", "Worst"], [2, 3, 4, 5])

    # Revenue base year
    r = 10
    ws.row_dimensions[r].height = 15
    label(ws, r, 2, "Revenue 2024A (USD MM)", bold=True)
    inp(ws, r, 3, 500.0, FMT_USD)
    inp(ws, r, 4, 500.0, FMT_USD)
    inp(ws, r, 5, 500.0, FMT_USD)

    # Revenue growth rates by year
    growth_rows = [
        (11, "Revenue Growth — 2025E", 0.05, 0.08, -0.02),
        (12, "Revenue Growth — 2026E", 0.05, 0.08, -0.02),
        (13, "Revenue Growth — 2027E", 0.05, 0.08, -0.02),
        (14, "Revenue Growth — 2028E", 0.05, 0.08, -0.02),
        (15, "Revenue Growth — 2029E", 0.05, 0.08, -0.02),
    ]
    for row_num, lbl, base, best, worst in growth_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl, indent=1)
        inp(ws, row_num, 3, base,  FMT_PCT)
        inp(ws, row_num, 4, best,  FMT_PCT)
        inp(ws, row_num, 5, worst, FMT_PCT)

    # EBITDA margins
    margin_rows = [
        (17, "EBITDA Margin — 2025E", 0.18, 0.22, 0.14),
        (18, "EBITDA Margin — 2026E", 0.18, 0.22, 0.14),
        (19, "EBITDA Margin — 2027E", 0.18, 0.22, 0.14),
        (20, "EBITDA Margin — 2028E", 0.19, 0.23, 0.14),
        (21, "EBITDA Margin — 2029E", 0.19, 0.23, 0.15),
    ]
    ws.row_dimensions[16].height = 6
    for row_num, lbl, base, best, worst in margin_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl, indent=1)
        inp(ws, row_num, 3, base,  FMT_PCT)
        inp(ws, row_num, 4, best,  FMT_PCT)
        inp(ws, row_num, 5, worst, FMT_PCT)

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 2 — COST STRUCTURE
    # ═══════════════════════════════════════════════════════════════════════════
    r = 23
    ws.row_dimensions[22].height = 8
    section_header(ws, r, "2.  COST STRUCTURE (% of Revenue — same all scenarios)",
                   col_start=2, col_end=9, bg=NAVY)

    cost_rows = [
        (24, "D&A (% Revenue)",                  0.04),
        (25, "Capital Expenditures (% Revenue)",  0.05),
        (26, "Cash Interest on Revolver (rate)",  0.055),
    ]
    ws.row_dimensions[23].height = 16
    for row_num, lbl, val_in in cost_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl)
        inp(ws, row_num, 3, val_in, FMT_PCT)
        note_c = ws.cell(row_num, 4, "same across all scenarios")
        note_c.font = Font(italic=True, color=GREY_MID, size=9, name="Calibri")
        note_c.alignment = align("left")

    r = 27
    ws.row_dimensions[r].height = 15
    label(ws, r, 2, "Tax Rate")
    inp(ws, r, 3, 0.25, FMT_PCT)
    ws.cell(r, 4, "same across all scenarios").font = Font(
        italic=True, color=GREY_MID, size=9, name="Calibri")
    ws.cell(r, 4).alignment = align("left")

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 3 — WORKING CAPITAL
    # ═══════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[28].height = 8
    section_header(ws, 29, "3.  WORKING CAPITAL ASSUMPTIONS",
                   col_start=2, col_end=9, bg=NAVY)

    wc_rows = [
        (30, "Accounts Receivable Days (DSO)",  55),
        (31, "Inventory Days (DIO)",             50),
        (32, "Accounts Payable Days (DPO)",      40),
    ]
    for row_num, lbl, days in wc_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl)
        inp(ws, row_num, 3, days, FMT_DAY)

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 4 — DEBT STRUCTURE
    # ═══════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[33].height = 8
    section_header(ws, 34, "4.  DEBT STRUCTURE",
                   col_start=2, col_end=9, bg=NAVY)

    debt_rows = [
        (35, "Term Loan — Opening Balance (USD MM)",  300.0, FMT_USD),
        (36, "Term Loan — Tenor (years)",                7,   "0"),
        (37, "Term Loan — Interest Rate",              0.065, FMT_PCT),
        (38, "Revolver — Commitment (USD MM)",          75.0, FMT_USD),
        (39, "Revolver — Interest Rate",               0.055, FMT_PCT),
        (40, "Revolver — Opening Draw (USD MM)",         0.0, FMT_USD),
    ]
    for row_num, lbl, val_in, fmt in debt_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl)
        inp(ws, row_num, 3, val_in, fmt)

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 5 — EQUITY & MARKET
    # ═══════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[41].height = 8
    section_header(ws, 42, "5.  EQUITY & MARKET DATA",
                   col_start=2, col_end=9, bg=NAVY)

    eq_rows = [
        (43, "Shares Outstanding (millions)",    20.0, FMT_USD),
        (44, "Current Share Price (USD)",         25.0, '"$"#,##0.00'),
        (45, "Market Capitalisation (USD MM)",   None, FMT_USD),   # formula
    ]
    for row_num, lbl, val_in, fmt in eq_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl)
        if val_in is not None:
            inp(ws, row_num, 3, val_in, fmt)
        else:
            # market cap = shares × price
            c = ws.cell(row_num, 3, "=C43*C44")
            c.number_format = FMT_USD
            c.fill = fill(PALE_BLUE)
            c.font = Font(bold=True, color=DARK_BLUE, size=10, name="Calibri")
            c.alignment = align("right")
            note_c = ws.cell(row_num, 4, "← calculated")
            note_c.font = Font(italic=True, color=GREY_MID, size=9, name="Calibri")
            note_c.alignment = align("left")

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 6 — WACC INPUTS
    # ═══════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[46].height = 8
    section_header(ws, 47, "6.  WACC INPUTS",
                   col_start=2, col_end=9, bg=NAVY)

    wacc_rows = [
        (48,  "Risk-Free Rate (Rf)",                      0.040,  FMT_PCT),
        (49,  "Equity Risk Premium (ERP)",                0.055,  FMT_PCT),
        (50,  "Size Premium",                             0.005,  FMT_PCT),
        (51,  "Beta (levered)",                           1.15,   "0.00"),
        (52,  "Cost of Equity [= Rf + β×ERP + SP]",       None,   FMT_PCT),
        (53,  "Pre-Tax Cost of Debt",                     0.065,  FMT_PCT),
        (54,  "Tax Rate (for Kd shield)",                 0.25,   FMT_PCT),
        (55,  "After-Tax Cost of Debt [= Kd×(1-T)]",      None,   FMT_PCT),
        (56,  "Target Weight — Equity",                   0.65,   FMT_PCT),
        (57,  "Target Weight — Debt",                     0.35,   FMT_PCT),
        (58,  "WACC [= Ke×We + Kd_at×Wd]",               None,   FMT_PCT),
    ]
    for row_num, lbl, val_in, fmt in wacc_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl, bold=(val_in is None))
        if val_in is not None:
            inp(ws, row_num, 3, val_in, fmt)
        else:
            if "Cost of Equity" in lbl:
                formula = "=C48+C51*C49+C50"
            elif "After-Tax" in lbl:
                formula = "=C53*(1-C54)"
            else:  # WACC
                formula = "=C52*C56+C55*C57"
            c = ws.cell(row_num, 3, formula)
            c.number_format = fmt
            c.fill = fill(PALE_BLUE)
            c.font = Font(bold=True, color=DARK_BLUE, size=10, name="Calibri")
            c.alignment = align("right")

    # ═══════════════════════════════════════════════════════════════════════════
    #  SECTION 7 — VALUATION PARAMETERS
    # ═══════════════════════════════════════════════════════════════════════════
    ws.row_dimensions[59].height = 8
    section_header(ws, 60, "7.  VALUATION PARAMETERS",
                   col_start=2, col_end=9, bg=NAVY)

    val_rows = [
        (61, "Terminal Growth Rate (g)",               0.025, FMT_PCT),
        (62, "Exit EV/EBITDA Multiple",                6.5,   FMT_X),
        (63, "Valuation Date",                         datetime.date(2025, 1, 1), 'MM/DD/YYYY'),
        (64, "Discount Mid-Year Convention?",          "Yes", "@"),
    ]
    for row_num, lbl, val_in, fmt in val_rows:
        ws.row_dimensions[row_num].height = 15
        label(ws, row_num, 2, lbl)
        c = inp(ws, row_num, 3, val_in, fmt if fmt != "@" else None)
        if fmt == "@":
            c.number_format = "@"

    # ═══════════════════════════════════════════════════════════════════════════
    #  RIGHT PANEL — QUICK REFERENCE / LEGEND
    # ═══════════════════════════════════════════════════════════════════════════
    ws.column_dimensions["F"].width = 3
    ws.column_dimensions["G"].width = 30
    ws.column_dimensions["H"].width = 18

    section_header(ws, 8, "COLOUR LEGEND",
                   col_start=7, col_end=9, bg=DARK_BLUE)
    legend = [
        (YELLOW_IN, "000000", "Input cell (editable)"),
        (PALE_BLUE,  DARK_BLUE, "Calculated / formula cell"),
        (LIGHT_GREEN, GREEN,   "Positive variance / Best"),
        (LIGHT_RED,   RED,     "Negative variance / Worst"),
        (GREY_BG,     GREY_DARK,"Reference / link cell"),
    ]
    for i, (bg_c, fg_c, desc) in enumerate(legend):
        r = 9 + i
        ws.row_dimensions[r].height = 16
        swatch = ws.cell(r, 7, "  " + desc)
        swatch.fill = fill(bg_c)
        swatch.font = Font(color=fg_c, size=9, name="Calibri", bold=True)
        swatch.alignment = align("left", "center")

    section_header(ws, 15, "SCENARIO DEFINITIONS",
                   col_start=7, col_end=9, bg=DARK_BLUE)
    sc_def = [
        ("Base",  "Management plan; mid-cycle margins"),
        ("Best",  "8% rev growth, 22% EBITDA margin"),
        ("Worst", "-2% rev growth, 14% EBITDA margin"),
    ]
    for i, (sc, desc) in enumerate(sc_def):
        r = 16 + i
        ws.row_dimensions[r].height = 16
        bg_c = PALE_BLUE if sc == "Base" else LIGHT_GREEN if sc == "Best" else LIGHT_RED
        fg_c = DARK_BLUE  if sc == "Base" else GREEN       if sc == "Best" else RED
        c1 = ws.cell(r, 7, sc)
        c1.fill = fill(bg_c); c1.font = Font(bold=True, color=fg_c, size=9, name="Calibri")
        c1.alignment = align("center")
        c2 = ws.cell(r, 8, desc)
        c2.fill = fill(bg_c); c2.font = Font(color=fg_c, size=9, name="Calibri")
        c2.alignment = align("left")

    section_header(ws, 20, "KEY OUTPUT SUMMARY (linked in later phases)",
                   col_start=7, col_end=9, bg=DARK_BLUE)
    placeholders = [
        "WACC (Base):",
        "DCF EV (Base):",
        "Equity Value / Share:",
        "EV/EBITDA Exit:",
        "IRR (implied):",
    ]
    for i, ph in enumerate(placeholders):
        r = 21 + i
        ws.row_dimensions[r].height = 15
        c = ws.cell(r, 7, ph)
        c.font = Font(italic=True, color=GREY_MID, size=9, name="Calibri")
        c.alignment = align("left", "center")
        tbd = ws.cell(r, 8, "— linked in later phases —")
        tbd.font = Font(italic=True, color=GREY_MID, size=9, name="Calibri")
        tbd.alignment = align("left", "center")

    # ── Thin bottom border under last row ──────────────────────────────────────
    for c in range(2, 6):
        ws.cell(64, c).border = border_bottom()

# ═══════════════════════════════════════════════════════════════════════════════
#  PLACEHOLDER HEADERS FOR ALL OTHER SHEETS
# ═══════════════════════════════════════════════════════════════════════════════
SHEET_SUBTITLES = {
    "Revenue Build":    "Detailed revenue build — Base / Best / Worst  (Phase 2)",
    "Income Statement": "Consolidated P&L  2024A – 2029E  (Phase 2)",
    "Balance Sheet":    "Assets, Liabilities & Equity  2024A – 2029E  (Phase 3)",
    "Cash Flow":        "Indirect-method Cash Flow Statement  (Phase 3)",
    "Debt Schedule":    "Term Loan amortization & Revolver  (Phase 2)",
    "Working Capital":  "AR / Inventory / AP day calculations  (Phase 2)",
    "Fixed Assets":     "PP&E roll-forward  (Phase 2)",
    "WACC":             "WACC build — CAPM cost of equity + after-tax cost of debt  (Phase 4)",
    "DCF Valuation":    "Free Cash Flow to Firm + Terminal Value + Equity Bridge  (Phase 4)",
    "Sensitivity":      "WACC × Terminal Growth two-way table  (Phase 4)",
    "Scenario Summary": "Base / Best / Worst KPI comparison  (Phase 5)",
    "Comparables":      "Public company EV/EBITDA comps (placeholder)  (Phase 5)",
    "Football Field":   "Valuation range bridge chart  (Phase 5)",
}

def build_placeholder(ws, title, subtitle):
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 60

    for r in range(1, 6):
        for c in range(1, 25):
            ws.cell(r, c).fill = fill(NAVY)

    ws.row_dimensions[2].height = 28
    t = ws.cell(2, 2, title.upper())
    t.font = Font(bold=True, color=GOLD, size=18, name="Calibri")
    t.alignment = align("left", "center")

    ws.row_dimensions[3].height = 18
    s = ws.cell(3, 2, subtitle)
    s.font = Font(color=WHITE, size=11, name="Calibri")
    s.alignment = align("left", "center")

    ws.row_dimensions[5].height = 14
    ph = ws.cell(5, 2,
        "◀  All inputs are driven from the Assumptions sheet.  "
        "This sheet will be fully built in the indicated phase.")
    ph.font = Font(italic=True, color=GREY_LIGHT, size=9, name="Calibri")
    ph.alignment = align("left", "center")


# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════════════════════
def main():
    print("Building Phase 1 workbook …")
    wb, sheets = build_workbook()

    print("  Building Cover …")
    build_cover(sheets["Cover"])

    print("  Building Assumptions …")
    build_assumptions(sheets["Assumptions"])

    for name, subtitle in SHEET_SUBTITLES.items():
        print(f"  Placeholder: {name} …")
        build_placeholder(sheets[name], name, subtitle)

    out_path = "/home/user/my-finance-plugins/MidCap_Industrial_Model.xlsx"
    wb.save(out_path)
    print(f"\n✓ Saved → {out_path}")
    print(f"  Sheets ({len(SHEET_NAMES)}): {', '.join(SHEET_NAMES)}")

if __name__ == "__main__":
    main()
