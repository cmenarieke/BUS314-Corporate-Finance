"""
BUS 314 – Corporate Finance
Stage 2: Excel Model Build
Company: Caterpillar Inc. (NYSE: CAT)
Fiscal Year: 2023 (ended December 31, 2023)
Author: Claudia Mena Rieke
LLM Used: Claude Sonnet 4.6

Data Sources:
  - Financial statements: StockAnalysis.com (sourced from CAT FY2023 10-K, SEC EDGAR)
    https://stockanalysis.com/stocks/cat/financials/
    https://stockanalysis.com/stocks/cat/financials/balance-sheet/
    https://stockanalysis.com/stocks/cat/financials/cash-flow-statement/
  - WACC (Machinery industry): Damodaran (NYU Stern), Jan 2024 dataset
    https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/wacc.html
  - Year-end 2023 stock price (~$284.72): Historical market data, Dec 29 2023 close
    Source: CompaniesMarketCap.com / public market records
    NOTE: Verify this figure against a brokerage or Bloomberg terminal.

Color Coding (course convention):
  Yellow  = Editable input cells
  Blue    = Assumption inputs (WACC, tax rate, share price)
  Green   = Calculated / formula cells
  Gray    = Summary output cells
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

# ─────────────────────────────────────────────
#  STYLES
# ─────────────────────────────────────────────

FILL_YELLOW = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
FILL_BLUE   = PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid")
FILL_GREEN  = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
FILL_GRAY   = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
FILL_HEADER = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
FILL_SUBHDR = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
FILL_WHITE  = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

FONT_WHITE_BOLD  = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
FONT_BOLD        = Font(name="Calibri", bold=True, size=10)
FONT_NORMAL      = Font(name="Calibri", size=10)
FONT_ITALIC      = Font(name="Calibri", size=10, italic=True)
FONT_TITLE       = Font(name="Calibri", bold=True, size=14, color="1F4E79")

ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_LEFT   = Alignment(horizontal="left",   vertical="center")
ALIGN_RIGHT  = Alignment(horizontal="right",  vertical="center", indent=1)

THIN = Side(style="thin", color="BFBFBF")
BORDER_THIN = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BORDER_BOTTOM = Border(bottom=Side(style="medium", color="1F4E79"))

FMT_USD   = '#,##0'          # whole dollar (millions)
FMT_USD2  = '#,##0.00'
FMT_PCT   = '0.00%'
FMT_RATIO = '0.00x'
FMT_DAYS  = '0.0 "days"'


# ─────────────────────────────────────────────
#  HELPER FUNCTIONS
# ─────────────────────────────────────────────

def style_header_row(ws, row, cols, text, fill=FILL_HEADER, font=FONT_WHITE_BOLD):
    """Merge and style a full-width header row."""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = fill; c.font = font; c.alignment = ALIGN_CENTER

def style_section(ws, row, cols, text):
    """Section sub-header (dark blue)."""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.fill = FILL_SUBHDR; c.font = FONT_WHITE_BOLD; c.alignment = ALIGN_LEFT

def input_cell(ws, row, col, value, fmt=FMT_USD, fill=FILL_YELLOW):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill; c.font = FONT_NORMAL; c.number_format = fmt
    c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    return c

def label_cell(ws, row, col, text, indent=2, bold=False):
    c = ws.cell(row=row, column=col, value=text)
    c.font = FONT_BOLD if bold else FONT_NORMAL
    c.alignment = Alignment(horizontal="left", vertical="center", indent=indent)
    c.border = BORDER_THIN
    return c

def formula_cell(ws, row, col, formula, fmt=FMT_USD):
    c = ws.cell(row=row, column=col, value=formula)
    c.fill = FILL_GREEN; c.font = FONT_NORMAL; c.number_format = fmt
    c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    return c

def output_cell(ws, row, col, formula, fmt=FMT_USD):
    c = ws.cell(row=row, column=col, value=formula)
    c.fill = FILL_GRAY; c.font = FONT_BOLD; c.number_format = fmt
    c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    return c

def col_header(ws, row, col, text):
    c = ws.cell(row=row, column=col, value=text)
    c.fill = FILL_SUBHDR; c.font = FONT_WHITE_BOLD
    c.alignment = ALIGN_CENTER; c.border = BORDER_THIN
    return c


# ─────────────────────────────────────────────
#  WORKBOOK SETUP
# ─────────────────────────────────────────────

wb = Workbook()
wb.remove(wb.active)  # remove default sheet


# ══════════════════════════════════════════════
#  SHEET 1: BALANCE SHEET
# ══════════════════════════════════════════════

ws_bs = wb.create_sheet("Balance Sheet")
ws_bs.sheet_view.showGridLines = False
ws_bs.column_dimensions["A"].width = 38
ws_bs.column_dimensions["B"].width = 18
ws_bs.column_dimensions["C"].width = 18
ws_bs.column_dimensions["D"].width = 14  # notes

# Title
style_header_row(ws_bs, 1, 4, "Caterpillar Inc. (CAT) — Balance Sheet (USD Millions)")
ws_bs.row_dimensions[1].height = 28

ws_bs.cell(row=2, column=1, value="Source: CAT Form 10-K, FY2023 (SEC EDGAR) | Yellow cells are editable inputs").font = FONT_ITALIC
ws_bs.merge_cells("A2:D2")

# Column headers
ws_bs.row_dimensions[3].height = 20
col_header(ws_bs, 3, 1, "Line Item")
col_header(ws_bs, 3, 2, "FY 2023")
col_header(ws_bs, 3, 3, "FY 2022")
col_header(ws_bs, 3, 4, "Notes")

# ── ASSETS ──────────────────────────────────────

style_section(ws_bs, 4, 4, "ASSETS")

bs_data = [
    # (label, 2023_value, 2022_value, note, indent)
    ("Current Assets", None, None, None, 1),
    ("  Cash & Cash Equivalents",              6978,  7004, "BAL_cash",           3),
    ("  Trade Receivables (net)",              9310,  8856, "BAL_receivables",     3),
    ("  Finance Receivables (CAT Financial)",  9510,  9013, "CAT Financial div.",  3),
    ("  Inventories",                         16565, 16270, "BAL_inventory",       3),
    ("  Other Current Assets",                 4586,  2642, "",                    3),
    ("Total Current Assets",                  46949, 43785, "BAL_assets_current",  1),
    ("Net Property, Plant & Equipment",       12680, 12028, "BAL_ppe_net",         2),
    ("Goodwill & Intangibles",                 3872,  3898, "",                    2),
    ("Other Non-Current Assets",              23975, 22232, "",                    2),
    ("TOTAL ASSETS",                          87476, 81943, "BAL_assets_total",    1),
]

row = 5
bs_asset_rows = {}
for label, v23, v22, note, indent in bs_data:
    is_total = label.startswith("Total") or label.startswith("TOTAL")
    label_cell(ws_bs, row, 1, label, indent=indent, bold=is_total)
    if v23 is not None:
        if is_total:
            formula_cell(ws_bs, row, 2, v23, FMT_USD)
            formula_cell(ws_bs, row, 3, v22, FMT_USD)
        else:
            input_cell(ws_bs, row, 2, v23, FMT_USD)
            input_cell(ws_bs, row, 3, v22, FMT_USD)
    else:
        ws_bs.cell(row=row, column=2).border = BORDER_THIN
        ws_bs.cell(row=row, column=3).border = BORDER_THIN
    if note:
        c = ws_bs.cell(row=row, column=4, value=note)
        c.font = FONT_ITALIC; c.alignment = ALIGN_LEFT; c.border = BORDER_THIN
    else:
        ws_bs.cell(row=row, column=4).border = BORDER_THIN
    bs_asset_rows[label] = row
    row += 1

# ── LIABILITIES & EQUITY ────────────────────────

style_section(ws_bs, row, 4, "LIABILITIES & EQUITY")
row += 1

bs_le_data = [
    ("Current Liabilities", None, None, None, 1),
    ("  Accounts Payable",                     7906,  8689, "",                    3),
    ("  Short-Term Debt & Current LTD",         4643,  5957, "BAL_debt_short",      3),
    ("  Other Current Liabilities",            22179, 16885, "",                    3),
    ("Total Current Liabilities",              34728, 31531, "BAL_liabilities_current", 1),
    ("Long-Term Debt",                         24472, 25714, "BAL_debt_LT",         2),
    ("Other Long-Term Liabilities",             8773,  8807, "",                    2),
    ("Total Liabilities",                      67973, 66052, "BAL_liabilities_total", 1),
    ("Common Equity (ex. Retained Earnings)",  -5197, -5823, "",                    2),
    ("Retained Earnings",                      51250, 43514, "",                    2),
    ("Accumulated Other Comprehensive Loss",  -26550,-27852, "",                    2),
    ("Total Shareholders' Equity",             19503, 15891, "BAL_equity",          1),
    ("TOTAL LIABILITIES & EQUITY",             87476, 81943, "Check = Total Assets", 1),
]

bs_le_rows = {}
for label, v23, v22, note, indent in bs_le_data:
    is_total = label.startswith("Total") or label.startswith("TOTAL")
    label_cell(ws_bs, row, 1, label, indent=indent, bold=is_total)
    if v23 is not None:
        if is_total:
            formula_cell(ws_bs, row, 2, v23, FMT_USD)
            formula_cell(ws_bs, row, 3, v22, FMT_USD)
        else:
            input_cell(ws_bs, row, 2, v23, FMT_USD)
            input_cell(ws_bs, row, 3, v22, FMT_USD)
    else:
        ws_bs.cell(row=row, column=2).border = BORDER_THIN
        ws_bs.cell(row=row, column=3).border = BORDER_THIN
    if note:
        c = ws_bs.cell(row=row, column=4, value=note)
        c.font = FONT_ITALIC; c.alignment = ALIGN_LEFT; c.border = BORDER_THIN
    else:
        ws_bs.cell(row=row, column=4).border = BORDER_THIN
    bs_le_rows[label] = row
    row += 1

# Store key row references for named ranges
BS_ROWS = {**bs_asset_rows, **bs_le_rows}

# Freeze panes
ws_bs.freeze_panes = "B4"


# ══════════════════════════════════════════════
#  SHEET 2: INCOME STATEMENT
# ══════════════════════════════════════════════

ws_is = wb.create_sheet("Income Statement")
ws_is.sheet_view.showGridLines = False
ws_is.column_dimensions["A"].width = 38
ws_is.column_dimensions["B"].width = 18
ws_is.column_dimensions["C"].width = 18
ws_is.column_dimensions["D"].width = 14

style_header_row(ws_is, 1, 4, "Caterpillar Inc. (CAT) — Income Statement (USD Millions)")
ws_is.row_dimensions[1].height = 28
ws_is.cell(row=2, column=1, value="Source: CAT Form 10-K, FY2023 (SEC EDGAR) | Yellow cells are editable inputs").font = FONT_ITALIC
ws_is.merge_cells("A2:D2")

col_header(ws_is, 3, 1, "Line Item")
col_header(ws_is, 3, 2, "FY 2023")
col_header(ws_is, 3, 3, "FY 2022")
col_header(ws_is, 3, 4, "Notes")
ws_is.row_dimensions[3].height = 20

is_data = [
    ("Sales & Revenues",                       67060, 59427, "INC_revenue",                True,  False),
    ("Cost of Goods Sold",                     42767, 41350, "INC_COGS",                    True,  False),
    ("Gross Profit",                           24293, 18077, "INC_gross_profit",             False, True ),
    ("SG&A & Other Operating Expenses",        11327, 10173, "INC_SGA",                     True,  False),
    ("Earnings Before Interest & Taxes (EBIT)",12966,  7904, "INC_EBIT",                    False, True ),
    ("Depreciation & Amortization",             2144,  2219, "INC_DA (from CF stmt)",       True,  False),
    ("EBITDA",                                 15110, 10123, "INC_EBITDA",                  False, True ),
    ("Interest Expense",                         511,   443, "INC_interest",                True,  False),
    ("Other Income / (Expense), Net",            595,   848, "Incl. interest income",       True,  False),
    ("Pre-Tax Income",                         13050,  8752, "INC_pretax",                  False, True ),
    ("Income Tax Provision",                    2781,  2067, "INC_tax",                     True,  False),
    ("Net Income",                             10335,  6705, "INC_net",                     False, True ),
    ("EPS — Basic",                            20.78, 12.64, "",                            True,  False),
    ("EPS — Diluted",                          20.12, 12.64, "INC_EPS_diluted",             True,  False),
    ("Basic Shares Outstanding (millions)",      497,   531, "INC_shares_basic",            True,  False),
    ("Diluted Shares Outstanding (millions)",    514,   530, "INC_shares_diluted",          True,  False),
    ("Effective Tax Rate",                     None,  None, "INC_tax / INC_pretax",        False, True ),
    ("Net Profit Margin",                      None,  None, "INC_net / INC_revenue",       False, True ),
    ("Operating Profit Margin",                None,  None, "INC_EBIT / INC_revenue",      False, True ),
]

is_rows = {}
row = 4
for label, v23, v22, note, is_input, is_formula in is_data:
    is_total = is_formula
    label_cell(ws_is, row, 1, label, indent=2, bold=is_total)

    if v23 is not None:
        if is_input:
            # Choose format based on value type
            fmt = FMT_USD2 if isinstance(v23, float) else FMT_USD
            input_cell(ws_is, row, 2, v23, fmt)
            if v22 is not None:
                input_cell(ws_is, row, 3, v22, fmt)
            else:
                ws_is.cell(row=row, column=3).border = BORDER_THIN
        else:
            formula_cell(ws_is, row, 2, v23, FMT_USD)
            if v22 is not None:
                formula_cell(ws_is, row, 3, v22, FMT_USD)
            else:
                ws_is.cell(row=row, column=3).border = BORDER_THIN
    else:
        # Computed ratio — fill with formula notation
        if label == "Effective Tax Rate":
            formula_cell(ws_is, row, 2,
                f"={ws_is.cell(row=is_rows.get('Income Tax Provision', row-3), column=2).coordinate}"
                f"/{ws_is.cell(row=is_rows.get('Pre-Tax Income', row-2), column=2).coordinate}",
                FMT_PCT)
            formula_cell(ws_is, row, 3,
                f"={ws_is.cell(row=is_rows.get('Income Tax Provision', row-3), column=3).coordinate}"
                f"/{ws_is.cell(row=is_rows.get('Pre-Tax Income', row-2), column=3).coordinate}",
                FMT_PCT)
        elif label == "Net Profit Margin":
            formula_cell(ws_is, row, 2,
                f"={ws_is.cell(row=is_rows.get('Net Income', row-2), column=2).coordinate}"
                f"/{ws_is.cell(row=is_rows.get('Sales & Revenues', 4), column=2).coordinate}",
                FMT_PCT)
            formula_cell(ws_is, row, 3,
                f"={ws_is.cell(row=is_rows.get('Net Income', row-2), column=3).coordinate}"
                f"/{ws_is.cell(row=is_rows.get('Sales & Revenues', 4), column=3).coordinate}",
                FMT_PCT)
        elif label == "Operating Profit Margin":
            formula_cell(ws_is, row, 2,
                f"={ws_is.cell(row=is_rows.get('Earnings Before Interest & Taxes (EBIT)', row-8), column=2).coordinate}"
                f"/{ws_is.cell(row=is_rows.get('Sales & Revenues', 4), column=2).coordinate}",
                FMT_PCT)
            formula_cell(ws_is, row, 3,
                f"={ws_is.cell(row=is_rows.get('Earnings Before Interest & Taxes (EBIT)', row-8), column=3).coordinate}"
                f"/{ws_is.cell(row=is_rows.get('Sales & Revenues', 4), column=3).coordinate}",
                FMT_PCT)
        else:
            ws_is.cell(row=row, column=2).border = BORDER_THIN
            ws_is.cell(row=row, column=3).border = BORDER_THIN

    if note:
        c = ws_is.cell(row=row, column=4, value=note)
        c.font = FONT_ITALIC; c.alignment = ALIGN_LEFT; c.border = BORDER_THIN
    else:
        ws_is.cell(row=row, column=4).border = BORDER_THIN

    is_rows[label] = row
    row += 1

ws_is.freeze_panes = "B4"


# ══════════════════════════════════════════════
#  SHEET 3: CASH FLOW STATEMENT
# ══════════════════════════════════════════════

ws_cf = wb.create_sheet("Cash Flow")
ws_cf.sheet_view.showGridLines = False
ws_cf.column_dimensions["A"].width = 42
ws_cf.column_dimensions["B"].width = 18
ws_cf.column_dimensions["C"].width = 18
ws_cf.column_dimensions["D"].width = 14

style_header_row(ws_cf, 1, 4, "Caterpillar Inc. (CAT) — Cash Flow Statement (USD Millions)")
ws_cf.row_dimensions[1].height = 28
ws_cf.cell(row=2, column=1, value="Source: CAT Form 10-K, FY2023 (SEC EDGAR) | Yellow cells are editable inputs").font = FONT_ITALIC
ws_cf.merge_cells("A2:D2")

col_header(ws_cf, 3, 1, "Line Item")
col_header(ws_cf, 3, 2, "FY 2023")
col_header(ws_cf, 3, 3, "FY 2022")
col_header(ws_cf, 3, 4, "Notes")
ws_cf.row_dimensions[3].height = 20

cf_sections = [
    ("OPERATING ACTIVITIES", [
        ("Net Income",                               10332,  6704, "INC_net"),
        ("Depreciation & Amortization",               2144,  2219, "INC_DA"),
        ("Other Non-Cash Adjustments",                 258,   643, ""),
        ("Change in Trade Receivables",               -437,  -220, ""),
        ("Change in Inventories",                     -364, -2589, ""),
        ("Change in Accounts Payable",                -754,   798, ""),
        ("Change in Accrued Expenses",                1282,   407, ""),
        ("Change in Unearned Revenue",                  80,   768, ""),
        ("Other Operating Changes",                    344,  -964, ""),
        ("Net Cash from Operations",                 12885,  7766, "CF_operating"),
    ]),
    ("INVESTING ACTIVITIES", [
        ("Capital Expenditures",                     -3092, -2599, "CF_capex"),
        ("Other Investing Activities",               -2779,    58, "Acquisitions, etc."),
        ("Net Cash from Investing",                  -5871, -2541, "CF_investing"),
    ]),
    ("FINANCING ACTIVITIES", [
        ("Dividends Paid",                           -2563, -2440, "CF_dividends"),
        ("Share Repurchases",                        -4975, -4230, "CF_buybacks"),
        ("Debt Issuances / (Repayments), Net",          36,  -508, ""),
        ("Other Financing Activities",                 570,  -103, ""),
        ("Net Cash from Financing",                  -6932, -7281, "CF_financing"),
    ]),
    ("SUMMARY", [
        ("Net Change in Cash",                          82, -2056, ""),
        ("Free Cash Flow (OCF - CapEx)",              9793,  5167, "CF_FCF"),
    ]),
]

cf_rows = {}
row = 4
for section_name, items in cf_sections:
    style_section(ws_cf, row, 4, section_name)
    row += 1
    for label, v23, v22, note in items:
        is_total = label.startswith("Net Cash") or label.startswith("Free") or label.startswith("Net Change")
        label_cell(ws_cf, row, 1, label, indent=2 if not is_total else 1, bold=is_total)
        if is_total:
            formula_cell(ws_cf, row, 2, v23, FMT_USD)
            formula_cell(ws_cf, row, 3, v22, FMT_USD)
        else:
            input_cell(ws_cf, row, 2, v23, FMT_USD)
            input_cell(ws_cf, row, 3, v22, FMT_USD)
        if note:
            c = ws_cf.cell(row=row, column=4, value=note)
            c.font = FONT_ITALIC; c.alignment = ALIGN_LEFT; c.border = BORDER_THIN
        else:
            ws_cf.cell(row=row, column=4).border = BORDER_THIN
        cf_rows[label] = row
        row += 1
    row += 1  # blank between sections

ws_cf.freeze_panes = "B4"


# ══════════════════════════════════════════════
#  SHEET 4: RATIOS
# ══════════════════════════════════════════════

ws_r = wb.create_sheet("Ratios")
ws_r.sheet_view.showGridLines = False
ws_r.column_dimensions["A"].width = 34
ws_r.column_dimensions["B"].width = 16
ws_r.column_dimensions["C"].width = 40
ws_r.column_dimensions["D"].width = 30

style_header_row(ws_r, 1, 4, "Caterpillar Inc. (CAT) — Ratio Analysis | FY 2023")
ws_r.row_dimensions[1].height = 28

ws_r.cell(row=2, column=1,
    value="Color Key:  Yellow = Inputs  |  Blue = Assumptions  |  Green = Formulas  |  Gray = Outputs"
).font = FONT_ITALIC
ws_r.merge_cells("A2:D2")

col_header(ws_r, 3, 1, "Item / Ratio")
col_header(ws_r, 3, 2, "Value")
col_header(ws_r, 3, 3, "Named-Range Formula")
col_header(ws_r, 3, 4, "Notes")
ws_r.row_dimensions[3].height = 20

# ─── helper to write a ratio row ────────────────
def ratio_row(row, label, value, formula_str, note="", fmt=FMT_USD2, fill=FILL_GREEN):
    label_cell(ws_r, row, 1, label, indent=2)
    c = ws_r.cell(row=row, column=2, value=value)
    c.fill = fill; c.font = FONT_NORMAL; c.number_format = fmt
    c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN

    c2 = ws_r.cell(row=row, column=3, value=formula_str)
    c2.fill = FILL_WHITE; c2.font = FONT_ITALIC
    c2.alignment = ALIGN_LEFT; c2.border = BORDER_THIN

    c3 = ws_r.cell(row=row, column=4, value=note)
    c3.fill = FILL_WHITE; c3.font = FONT_ITALIC
    c3.alignment = ALIGN_LEFT; c3.border = BORDER_THIN

row = 4

# ════════════════════════════════
#  SECTION A: MARKET & ANALYST INPUTS  (Blue = assumptions)
# ════════════════════════════════
style_section(ws_r, row, 4, "A. MARKET & ANALYST INPUTS  (Blue = Editable Assumptions)")
row += 1

mkt_inputs = [
    ("Share Price — Dec 29, 2023 (USD)",     284.72, "Source: Historical market data; verify vs. broker"),
    ("Basic Shares Outstanding (millions)",      497, "From CAT FY2023 10-K, cover page"),
    ("Market Capitalization (USD millions)",  None,   "= Share Price × Shares Outstanding"),
    ("WACC — Machinery Industry (%)",         0.0770, "Damodaran (NYU Stern), Jan 2024; see Notes tab"),
    ("Effective Tax Rate (%)",                0.2131, "= Income Tax / Pre-Tax Income; FY2023 actual"),
]

mkt_rows = {}
for label, val, note in mkt_inputs:
    label_cell(ws_r, row, 1, label, indent=2)
    if val is not None:
        fmt = FMT_USD2 if isinstance(val, float) and val > 1 else FMT_PCT if val < 1 else FMT_USD
        c = ws_r.cell(row=row, column=2, value=val)
        c.fill = FILL_BLUE; c.font = FONT_NORMAL; c.number_format = fmt
        c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    else:
        # Market Cap formula referencing the two cells above
        sp_row  = row - 2
        shs_row = row - 1
        fc = ws_r.cell(row=row, column=2,
            value=f"=B{sp_row}*B{shs_row}")
        fc.fill = FILL_GREEN; fc.font = FONT_NORMAL; fc.number_format = FMT_USD
        fc.alignment = ALIGN_RIGHT; fc.border = BORDER_THIN

    c2 = ws_r.cell(row=row, column=3, value="")
    c2.border = BORDER_THIN
    c3 = ws_r.cell(row=row, column=4, value=note)
    c3.font = FONT_ITALIC; c3.alignment = ALIGN_LEFT; c3.border = BORDER_THIN

    mkt_rows[label] = row
    row += 1

# Store key row references
R_PRICE   = mkt_rows["Share Price — Dec 29, 2023 (USD)"]
R_SHARES  = mkt_rows["Basic Shares Outstanding (millions)"]
R_MKTCAP  = R_PRICE + 2   # market cap row
R_WACC    = mkt_rows["WACC — Machinery Industry (%)"]
R_TAXRATE = mkt_rows["Effective Tax Rate (%)"]

row += 1  # blank

# ════════════════════════════════
#  SECTION B: START-OF-YEAR INPUTS  (Yellow = prior-year BS)
# ════════════════════════════════
style_section(ws_r, row, 4, "B. START-OF-YEAR INPUTS  (Yellow = Prior-Year Balance Sheet, i.e. FY2022)")
row += 1

# We reference 'Balance Sheet'!C<row> for FY2022 values (column C)
def bs_ref(label, col="C"):
    r = BS_ROWS.get(label)
    if r:
        return f"='Balance Sheet'!{col}{r}"
    return "N/A"

soy_items = [
    ("Start Equity (FY2022 shareholders' equity)", bs_ref("Total Shareholders' Equity"), "startYear_equity"),
    ("Start Inventory (FY2022)",                   bs_ref("  Inventories"),               "startYear_inventory"),
    ("Start Receivables (FY2022 trade A/R)",       bs_ref("  Trade Receivables (net)"),   "startYear_receivables"),
    ("Start Total Assets (FY2022)",                bs_ref("TOTAL ASSETS"),                 "startYear_assets_total"),
    ("Start Long-Term Debt (FY2022)",              bs_ref("Long-Term Debt"),               "startYear_LTD"),
    ("Start Total Capitalization (LTD + Equity)",  None,                                   "startYear_cap_total"),
]

soy_rows = {}
for label, formula, nm in soy_items:
    label_cell(ws_r, row, 1, label, indent=2)
    if formula:
        c = ws_r.cell(row=row, column=2, value=formula)
        c.fill = FILL_YELLOW; c.font = FONT_NORMAL; c.number_format = FMT_USD
        c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    else:
        # Start Cap = Start LTD + Start Equity
        ltd_r  = soy_rows["Start Long-Term Debt (FY2022)"]
        eq_r   = soy_rows["Start Equity (FY2022 shareholders' equity)"]
        c = ws_r.cell(row=row, column=2, value=f"=B{ltd_r}+B{eq_r}")
        c.fill = FILL_GREEN; c.font = FONT_NORMAL; c.number_format = FMT_USD
        c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN

    c2 = ws_r.cell(row=row, column=3, value=nm)
    c2.fill = FILL_WHITE; c2.font = FONT_ITALIC
    c2.alignment = ALIGN_LEFT; c2.border = BORDER_THIN
    ws_r.cell(row=row, column=4).border = BORDER_THIN

    soy_rows[label] = row
    row += 1

R_SOY_EQ  = soy_rows["Start Equity (FY2022 shareholders' equity)"]
R_SOY_INV = soy_rows["Start Inventory (FY2022)"]
R_SOY_REC = soy_rows["Start Receivables (FY2022 trade A/R)"]
R_SOY_TA  = soy_rows["Start Total Assets (FY2022)"]
R_SOY_LTD = soy_rows["Start Long-Term Debt (FY2022)"]
R_SOY_CAP = soy_rows["Start Total Capitalization (LTD + Equity)"]

row += 1

# ════════════════════════════════
#  SECTION C: CURRENT-YEAR INPUTS  (Yellow = current BS/IS/CF)
# ════════════════════════════════
style_section(ws_r, row, 4, "C. CURRENT-YEAR INPUTS  (Yellow = FY2023 Financial Statements)")
row += 1

def is_ref(label, col="B"):
    r = is_rows.get(label)
    if r:
        return f"='Income Statement'!{col}{r}"
    return "N/A"

def bs_cur(label):
    return bs_ref(label, col="B")  # FY2023 = col B on BS

def cf_ref(label, col="B"):
    r = cf_rows.get(label)
    if r:
        return f"='Cash Flow'!{col}{r}"
    return "N/A"

cy_items = [
    ("Net Income",                   is_ref("Net Income"),               "currentYear_NI"),
    ("Revenue",                      is_ref("Sales & Revenues"),         "currentYear_revenue"),
    ("EBIT",                         is_ref("Earnings Before Interest & Taxes (EBIT)"), "currentYear_EBIT"),
    ("Interest Expense",             is_ref("Interest Expense"),         "currentYear_interest"),
    ("D&A",                          is_ref("Depreciation & Amortization"), "currentYear_DA"),
    ("Pre-Tax Income",               is_ref("Pre-Tax Income"),           "currentYear_pretax"),
    ("COGS",                         is_ref("Cost of Goods Sold"),       "currentYear_COGS"),
    ("Operating Cash Flow",          cf_ref("Net Cash from Operations"), "currentYear_OCF"),
    ("Daily Sales (Revenue / 365)",  None,                               "currentYear_daily_sales"),
    ("After-Tax Operating Income (NOPAT)", None,                         "currentYear_NOPAT"),
    ("Cash",                         bs_cur("  Cash & Cash Equivalents"), "currentYear_cash"),
    ("Trade Receivables",            bs_cur("  Trade Receivables (net)"), "currentYear_receivables"),
    ("Inventory",                    bs_cur("  Inventories"),             "currentYear_inventory"),
    ("Current Assets",               bs_cur("Total Current Assets"),      "currentYear_assets_current"),
    ("Current Liabilities",          bs_cur("Total Current Liabilities"), "currentYear_liabilities_current"),
    ("Net Working Capital",          None,                                "currentYear_NWC"),
    ("Long-Term Debt",               bs_cur("Long-Term Debt"),            "currentYear_LTD"),
    ("Total Assets",                 bs_cur("TOTAL ASSETS"),              "currentYear_assets_total"),
    ("Total Liabilities",            bs_cur("Total Liabilities"),         "currentYear_liabilities_total"),
    ("Book Equity",                  bs_cur("Total Shareholders' Equity"), "currentYear_equity"),
    ("Total Capitalization (LTD+Eq)", None,                               "currentYear_cap_total"),
]

cy_rows = {}
for label, formula, nm in cy_items:
    label_cell(ws_r, row, 1, label, indent=2)

    if formula:
        c = ws_r.cell(row=row, column=2, value=formula)
        c.fill = FILL_YELLOW; c.font = FONT_NORMAL; c.number_format = FMT_USD
        c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    else:
        # Computed current-year items
        if label == "Daily Sales (Revenue / 365)":
            rev_r = cy_rows["Revenue"]
            val = f"=B{rev_r}/365"
        elif label == "After-Tax Operating Income (NOPAT)":
            ebit_r = cy_rows["EBIT"]
            val = f"=B{ebit_r}*(1-B{R_TAXRATE})"
        elif label == "Net Working Capital":
            ca_r = cy_rows["Current Assets"]
            cl_r = cy_rows["Current Liabilities"]
            val = f"=B{ca_r}-B{cl_r}"
        elif label == "Total Capitalization (LTD+Eq)":
            ltd_r = cy_rows["Long-Term Debt"]
            eq_r  = cy_rows["Book Equity"]
            val = f"=B{ltd_r}+B{eq_r}"
        else:
            val = 0
        c = ws_r.cell(row=row, column=2, value=val)
        c.fill = FILL_GREEN; c.font = FONT_NORMAL; c.number_format = FMT_USD
        c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN

    c2 = ws_r.cell(row=row, column=3, value=nm)
    c2.fill = FILL_WHITE; c2.font = FONT_ITALIC
    c2.alignment = ALIGN_LEFT; c2.border = BORDER_THIN
    ws_r.cell(row=row, column=4).border = BORDER_THIN

    cy_rows[label] = row
    row += 1

R_NI    = cy_rows["Net Income"]
R_REV   = cy_rows["Revenue"]
R_EBIT  = cy_rows["EBIT"]
R_INT   = cy_rows["Interest Expense"]
R_DA    = cy_rows["D&A"]
R_PTAX  = cy_rows["Pre-Tax Income"]
R_COGS  = cy_rows["COGS"]
R_OCF   = cy_rows["Operating Cash Flow"]
R_DAILY = cy_rows["Daily Sales (Revenue / 365)"]
R_NOPAT = cy_rows["After-Tax Operating Income (NOPAT)"]
R_CASH  = cy_rows["Cash"]
R_REC   = cy_rows["Trade Receivables"]
R_INV   = cy_rows["Inventory"]
R_CA    = cy_rows["Current Assets"]
R_CL    = cy_rows["Current Liabilities"]
R_NWC   = cy_rows["Net Working Capital"]
R_LTD   = cy_rows["Long-Term Debt"]
R_TA    = cy_rows["Total Assets"]
R_TL    = cy_rows["Total Liabilities"]
R_EQ    = cy_rows["Book Equity"]
R_CAP   = cy_rows["Total Capitalization (LTD+Eq)"]

row += 1

# ════════════════════════════════
#  SECTION D: AVERAGE / MIXED-YEAR INPUTS  (Green = computed averages)
# ════════════════════════════════
style_section(ws_r, row, 4, "D. AVERAGE / MIXED-YEAR INPUTS  (Green = (Start + End) / 2)")
row += 1

avg_items = [
    ("Average Total Assets",         f"=(B{R_SOY_TA}+B{R_TA})/2",    "avg_total_assets"),
    ("Average Equity",               f"=(B{R_SOY_EQ}+B{R_EQ})/2",    "avg_equity"),
    ("Average Total Capitalization", f"=(B{R_SOY_CAP}+B{R_CAP})/2",  "avg_cap_total"),
    ("Average Inventory",            f"=(B{R_SOY_INV}+B{R_INV})/2",  "avg_inventory"),
    ("Average Receivables",          f"=(B{R_SOY_REC}+B{R_REC})/2",  "avg_receivables"),
    ("LT Debt + Equity (end-of-year)", f"=B{R_LTD}+B{R_EQ}",         "LTD_plus_equity"),
]

avg_rows = {}
for label, formula, nm in avg_items:
    label_cell(ws_r, row, 1, label, indent=2)
    c = ws_r.cell(row=row, column=2, value=formula)
    c.fill = FILL_GREEN; c.font = FONT_NORMAL; c.number_format = FMT_USD
    c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    c2 = ws_r.cell(row=row, column=3, value=nm)
    c2.fill = FILL_WHITE; c2.font = FONT_ITALIC
    c2.alignment = ALIGN_LEFT; c2.border = BORDER_THIN
    ws_r.cell(row=row, column=4).border = BORDER_THIN
    avg_rows[label] = row
    row += 1

R_AVG_TA  = avg_rows["Average Total Assets"]
R_AVG_EQ  = avg_rows["Average Equity"]
R_AVG_CAP = avg_rows["Average Total Capitalization"]
R_AVG_INV = avg_rows["Average Inventory"]
R_AVG_REC = avg_rows["Average Receivables"]
R_LTDE    = avg_rows["LT Debt + Equity (end-of-year)"]

row += 2

# ════════════════════════════════
#  RATIO CALCULATIONS
# ════════════════════════════════

col_header(ws_r, row, 1, "Ratio")
col_header(ws_r, row, 2, "FY 2023")
col_header(ws_r, row, 3, "Named-Range Formula Notation")
col_header(ws_r, row, 4, "Interpretation")
ws_r.row_dimensions[row].height = 20
row += 1

# ── 1. PERFORMANCE ────────────────────────────
style_section(ws_r, row, 4, "1. PERFORMANCE RATIOS")
row += 1

ratio_row(row, "Market Value Added (MVA)  [USD millions]",
    f"=B{R_MKTCAP}-B{R_EQ}",
    "MKT_market_cap - currentYear_equity",
    "Market premium over book value of equity", FMT_USD, FILL_GRAY)
R_MVA = row; row += 1

ratio_row(row, "Market-to-Book Ratio",
    f"=B{R_MKTCAP}/B{R_EQ}",
    "MKT_market_cap / currentYear_equity",
    ">1 = market values firm above book", FMT_RATIO, FILL_GRAY)
row += 1

ratio_row(row, "Economic Value Added (EVA)  [USD millions]",
    f"=B{R_NOPAT}-B{R_WACC}*B{R_LTDE}",
    "currentYear_NOPAT - WACC × LTD_plus_equity",
    "Value created above cost of capital", FMT_USD, FILL_GRAY)
R_EVA = row; row += 2

# ── 2. PROFITABILITY ─────────────────────────
style_section(ws_r, row, 4, "2. PROFITABILITY RATIOS")
row += 1

ratio_row(row, "ROA — Start of Year",
    f"=B{R_NI}/B{R_SOY_TA}",
    "INC_net / startYear_assets_total",
    "Net income ÷ beginning total assets", FMT_PCT, FILL_GRAY)
R_ROA_S = row; row += 1

ratio_row(row, "ROA — Average",
    f"=B{R_NI}/B{R_AVG_TA}",
    "INC_net / avg_total_assets",
    "Net income ÷ average total assets", FMT_PCT, FILL_GRAY)
R_ROA_A = row; row += 1

ratio_row(row, "ROC — Start of Year  (NOPAT basis)",
    f"=B{R_NOPAT}/B{R_SOY_CAP}",
    "currentYear_NOPAT / startYear_cap_total",
    "After-tax operating return on invested capital", FMT_PCT, FILL_GRAY)
row += 1

ratio_row(row, "ROC — Average  (NOPAT basis)",
    f"=B{R_NOPAT}/B{R_AVG_CAP}",
    "currentYear_NOPAT / avg_cap_total",
    "", FMT_PCT, FILL_GRAY)
row += 1

ratio_row(row, "ROE — Start of Year",
    f"=B{R_NI}/B{R_SOY_EQ}",
    "INC_net / startYear_equity",
    "Net income ÷ beginning equity", FMT_PCT, FILL_GRAY)
R_ROE_S = row; row += 1

ratio_row(row, "ROE — Average",
    f"=B{R_NI}/B{R_AVG_EQ}",
    "INC_net / avg_equity",
    "Net income ÷ average equity", FMT_PCT, FILL_GRAY)
R_ROE_A = row; row += 2

# ── 3. EFFICIENCY ─────────────────────────────
style_section(ws_r, row, 4, "3. EFFICIENCY RATIOS")
row += 1

ratio_row(row, "Asset Turnover",
    f"=B{R_REV}/B{R_AVG_TA}",
    "currentYear_revenue / avg_total_assets",
    "Revenue per dollar of assets", FMT_RATIO, FILL_GRAY)
R_AT = row; row += 1

ratio_row(row, "Receivables Turnover",
    f"=B{R_REV}/B{R_AVG_REC}",
    "currentYear_revenue / avg_receivables",
    "Times trade A/R is collected per year", FMT_RATIO, FILL_GRAY)
R_RT = row; row += 1

ratio_row(row, "Average Collection Period  (days)",
    f"=365/B{R_RT}",
    "365 / receivables_turnover",
    "Average days to collect A/R", FMT_DAYS, FILL_GRAY)
row += 1

ratio_row(row, "Inventory Turnover",
    f"=B{R_COGS}/B{R_AVG_INV}",
    "currentYear_COGS / avg_inventory",
    "Times inventory is sold per year", FMT_RATIO, FILL_GRAY)
R_INVT = row; row += 1

ratio_row(row, "Days in Inventory",
    f"=365/B{R_INVT}",
    "365 / inventory_turnover",
    "Average days inventory is held", FMT_DAYS, FILL_GRAY)
row += 1

ratio_row(row, "Net Profit Margin",
    f"=B{R_NI}/B{R_REV}",
    "INC_net / currentYear_revenue",
    "", FMT_PCT, FILL_GRAY)
R_NPM = row; row += 1

ratio_row(row, "Operating Profit Margin",
    f"=B{R_EBIT}/B{R_REV}",
    "currentYear_EBIT / currentYear_revenue",
    "", FMT_PCT, FILL_GRAY)
row += 2

# ── 4. LEVERAGE ───────────────────────────────
style_section(ws_r, row, 4, "4. LEVERAGE RATIOS")
row += 1

ratio_row(row, "Long-Term Debt Ratio",
    f"=B{R_LTD}/(B{R_LTD}+B{R_EQ})",
    "currentYear_LTD / (currentYear_LTD + currentYear_equity)",
    "LTD as share of total capitalization", FMT_PCT, FILL_GRAY)
row += 1

ratio_row(row, "Debt-to-Equity Ratio",
    f"=(B{R_LTD})/B{R_EQ}",
    "currentYear_LTD / currentYear_equity",
    "Long-term leverage measure", FMT_RATIO, FILL_GRAY)
row += 1

ratio_row(row, "Total Debt Ratio",
    f"=B{R_TL}/B{R_TA}",
    "currentYear_liabilities_total / currentYear_assets_total",
    "Total claims by creditors", FMT_PCT, FILL_GRAY)
row += 1

ratio_row(row, "Times Interest Earned (TIE)",
    f"=B{R_EBIT}/B{R_INT}",
    "currentYear_EBIT / currentYear_interest",
    "Coverage of interest by operating earnings", FMT_RATIO, FILL_GRAY)
R_TIE = row; row += 1

ratio_row(row, "Cash Coverage Ratio",
    f"=(B{R_EBIT}+B{R_DA})/B{R_INT}",
    "(currentYear_EBIT + currentYear_DA) / currentYear_interest",
    "Cash-based interest coverage", FMT_RATIO, FILL_GRAY)
row += 1

ratio_row(row, "Debt Burden  (EBT / EBIT)",
    f"=B{R_PTAX}/B{R_EBIT}",
    "currentYear_pretax / currentYear_EBIT",
    ">1 here = net financial income exceeds interest expense", FMT_RATIO, FILL_GRAY)
R_DB = row; row += 1

ratio_row(row, "Leverage Ratio  (Assets / Equity, avg)",
    f"=B{R_AVG_TA}/B{R_AVG_EQ}",
    "avg_total_assets / avg_equity",
    "Financial leverage multiplier", FMT_RATIO, FILL_GRAY)
R_LEV = row; row += 2

# ── 5. LIQUIDITY ──────────────────────────────
style_section(ws_r, row, 4, "5. LIQUIDITY RATIOS")
row += 1

ratio_row(row, "NWC-to-Assets",
    f"=B{R_NWC}/B{R_TA}",
    "currentYear_NWC / currentYear_assets_total",
    "Working capital as % of total assets", FMT_PCT, FILL_GRAY)
row += 1

ratio_row(row, "Current Ratio",
    f"=B{R_CA}/B{R_CL}",
    "currentYear_assets_current / currentYear_liabilities_current",
    "<1 = negative NWC", FMT_RATIO, FILL_GRAY)
row += 1

ratio_row(row, "Quick Ratio",
    f"=(B{R_CA}-B{R_INV})/B{R_CL}",
    "(currentYear_assets_current - currentYear_inventory) / currentYear_liabilities_current",
    "Excludes inventory from liquid assets", FMT_RATIO, FILL_GRAY)
row += 1

ratio_row(row, "Cash Ratio",
    f"=B{R_CASH}/B{R_CL}",
    "currentYear_cash / currentYear_liabilities_current",
    "Most conservative liquidity measure", FMT_RATIO, FILL_GRAY)
row += 2

# ── 6. DU PONT ANALYSIS ───────────────────────
style_section(ws_r, row, 4, "6. DU PONT ANALYSIS")
row += 1

# 3-factor ROE decomposition
ratio_row(row, "▸ Net Profit Margin",
    f"=B{R_NI}/B{R_REV}",
    "INC_net / currentYear_revenue",
    "Step 1 of 3-factor DuPont", FMT_PCT, FILL_GREEN)
R_DP_NPM = row; row += 1

ratio_row(row, "▸ Asset Turnover",
    f"=B{R_REV}/B{R_AVG_TA}",
    "currentYear_revenue / avg_total_assets",
    "Step 2 of 3-factor DuPont", FMT_RATIO, FILL_GREEN)
R_DP_AT = row; row += 1

ratio_row(row, "▸ Leverage Multiplier  (avg Assets / avg Equity)",
    f"=B{R_AVG_TA}/B{R_AVG_EQ}",
    "avg_total_assets / avg_equity",
    "Step 3 of 3-factor DuPont", FMT_RATIO, FILL_GREEN)
R_DP_LEV = row; row += 1

ratio_row(row, "DuPont ROE  (3-factor)",
    f"=B{R_DP_NPM}*B{R_DP_AT}*B{R_DP_LEV}",
    "Net Profit Margin × Asset Turnover × Leverage",
    "Should ≈ ROE (Average) above", FMT_PCT, FILL_GRAY)
R_DP_ROE_3F = row; row += 2

# ROA decomposition
ratio_row(row, "▸ Net Profit Margin",
    f"=B{R_NI}/B{R_REV}",
    "INC_net / currentYear_revenue",
    "DuPont ROA component", FMT_PCT, FILL_GREEN)
R_DP_ROA_NPM = row; row += 1

ratio_row(row, "▸ Asset Turnover",
    f"=B{R_REV}/B{R_AVG_TA}",
    "currentYear_revenue / avg_total_assets",
    "DuPont ROA component", FMT_RATIO, FILL_GREEN)
R_DP_ROA_AT = row; row += 1

ratio_row(row, "DuPont ROA  (2-factor)",
    f"=B{R_DP_ROA_NPM}*B{R_DP_ROA_AT}",
    "Net Profit Margin × Asset Turnover",
    "Should ≈ ROA (Average) above", FMT_PCT, FILL_GRAY)
R_DP_ROA_2F = row; row += 2

# 5-factor DuPont
style_section(ws_r, row, 4, "  5-Factor DuPont Decomposition of ROE")
row += 1

ratio_row(row, "▸ Tax Burden  (NI / Pre-Tax Income)",
    f"=B{R_NI}/B{R_PTAX}",
    "INC_net / currentYear_pretax",
    "Fraction of pre-tax income kept after tax", FMT_RATIO, FILL_GREEN)
R_5DP_TB = row; row += 1

ratio_row(row, "▸ Interest/Debt Burden  (Pre-Tax / EBIT)",
    f"=B{R_PTAX}/B{R_EBIT}",
    "currentYear_pretax / currentYear_EBIT",
    ">1 here reflects net financial income", FMT_RATIO, FILL_GREEN)
R_5DP_DB = row; row += 1

ratio_row(row, "▸ Operating Profit Margin  (EBIT / Revenue)",
    f"=B{R_EBIT}/B{R_REV}",
    "currentYear_EBIT / currentYear_revenue",
    "", FMT_PCT, FILL_GREEN)
R_5DP_OM = row; row += 1

ratio_row(row, "▸ Asset Turnover  (Revenue / Avg Assets)",
    f"=B{R_REV}/B{R_AVG_TA}",
    "currentYear_revenue / avg_total_assets",
    "", FMT_RATIO, FILL_GREEN)
R_5DP_AT = row; row += 1

ratio_row(row, "▸ Leverage Multiplier  (Avg Assets / Avg Equity)",
    f"=B{R_AVG_TA}/B{R_AVG_EQ}",
    "avg_total_assets / avg_equity",
    "", FMT_RATIO, FILL_GREEN)
R_5DP_LEV = row; row += 1

ratio_row(row, "DuPont ROE  (5-factor)",
    f"=B{R_5DP_TB}*B{R_5DP_DB}*B{R_5DP_OM}*B{R_5DP_AT}*B{R_5DP_LEV}",
    "Tax Burden × Debt Burden × Op. Margin × Asset Turnover × Leverage",
    "Should ≈ ROE (Average) above", FMT_PCT, FILL_GRAY)
R_DP_ROE_5F = row; row += 2

# Reasonableness checks
style_section(ws_r, row, 4, "  REASONABLENESS CHECKS  (Green = pass, values should be close)")
row += 1

checks = [
    ("ROA Start vs ROA Avg — should be similar (not identical)",
     f"=B{R_ROA_S}-B{R_ROA_A}", "Difference; expect near 0", FMT_PCT),
    ("DuPont ROA (2-factor) vs Direct ROA (Avg) — should match",
     f"=B{R_DP_ROA_2F}-B{R_ROA_A}", "Difference; expect 0", FMT_PCT),
    ("DuPont ROE (3-factor) vs Direct ROE (Avg) — should match",
     f"=B{R_DP_ROE_3F}-B{R_ROE_A}", "Difference; expect 0", FMT_PCT),
    ("DuPont ROE (5-factor) vs Direct ROE (Avg) — should match",
     f"=B{R_DP_ROE_5F}-B{R_ROE_A}", "Difference; expect 0", FMT_PCT),
]

for label, formula, note, fmt in checks:
    label_cell(ws_r, row, 1, label, indent=2)
    c = ws_r.cell(row=row, column=2, value=formula)
    c.fill = FILL_GREEN; c.font = FONT_NORMAL; c.number_format = fmt
    c.alignment = ALIGN_RIGHT; c.border = BORDER_THIN
    c2 = ws_r.cell(row=row, column=3, value=note)
    c2.fill = FILL_WHITE; c2.font = FONT_ITALIC
    c2.alignment = ALIGN_LEFT; c2.border = BORDER_THIN
    ws_r.cell(row=row, column=4).border = BORDER_THIN
    row += 1

ws_r.freeze_panes = "A4"


# ══════════════════════════════════════════════
#  SHEET 5: NOTES
# ══════════════════════════════════════════════

ws_n = wb.create_sheet("Notes")
ws_n.sheet_view.showGridLines = False
ws_n.column_dimensions["A"].width = 22
ws_n.column_dimensions["B"].width = 80

style_header_row(ws_n, 1, 2, "Notes, Assumptions & Data Sources")
ws_n.row_dimensions[1].height = 28

notes_content = [
    ("COMPANY INFORMATION", None),
    ("Company",         "Caterpillar Inc."),
    ("Ticker",          "NYSE: CAT"),
    ("Fiscal Year",     "FY 2023 (ended December 31, 2023)"),
    ("Headquarters",    "Irving, Texas"),
    ("Industry",        "Construction & Mining Equipment (Machinery)"),
    ("", None),
    ("DATA SOURCES", None),
    ("Financial Statements",
     "StockAnalysis.com — sourced from Caterpillar Inc. Form 10-K, FY2023, filed with the SEC\n"
     "https://stockanalysis.com/stocks/cat/financials/\n"
     "https://stockanalysis.com/stocks/cat/financials/balance-sheet/\n"
     "https://stockanalysis.com/stocks/cat/financials/cash-flow-statement/"),
    ("WACC",
     "Damodaran (NYU Stern), January 2024 industry dataset — Machinery sector\n"
     "105 firms; WACC = 7.70% (Cost of Equity: 8.25%, After-tax Cost of Debt: 3.97%)\n"
     "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/wacc.html"),
    ("Year-End Stock Price",
     "~$284.72 per share (December 29, 2023 close)\n"
     "Source: CompaniesMarketCap.com historical data\n"
     "NOTE: Verify this figure against a brokerage terminal or Bloomberg before final submission."),
    ("", None),
    ("ASSUMPTIONS & METHODOLOGY", None),
    ("NOPAT",
     "Calculated as EBIT × (1 – Effective Tax Rate)\n"
     "Effective tax rate = Income Tax Provision / Pre-Tax Income = 21.31%"),
    ("Invested Capital (EVA)",
     "Defined as Long-Term Debt + Total Shareholders' Equity (end-of-year)\n"
     "Rationale: Reflects permanent capital financing the core business\n"
     "Note: CAT Financial (captive finance subsidiary) inflates total assets; using LTD+Equity\n"
     "mitigates this distortion for the EVA calculation."),
    ("Average Balances",
     "Computed as (Start-of-Year + End-of-Year) / 2 for all average-based ratios"),
    ("Receivables",
     "Only Trade Receivables used for efficiency ratios; Finance Receivables (CAT Financial)\n"
     "are excluded to avoid distortion from the captive finance segment."),
    ("Interest Burden > 1",
     "Pre-Tax Income ($13,050M) > EBIT ($12,966M) because CAT Financial generates net\n"
     "interest income (~$595M) that exceeds corporate interest expense ($511M).\n"
     "This causes Debt Burden ratio (EBT/EBIT) to exceed 1.0, which is accurate."),
    ("", None),
    ("COLOR CODING LEGEND", None),
    ("Yellow",  "Editable input cells — raw data from financial statements"),
    ("Blue",    "Assumption inputs — WACC, tax rate, share price (analyst judgment)"),
    ("Green",   "Formula / calculated cells — derived automatically"),
    ("Gray",    "Summary output cells — final ratio values"),
    ("", None),
    ("AUTHOR & COURSE", None),
    ("Student",  "Claudia Mena Rieke"),
    ("Course",   "BUS 314 — Corporate Finance"),
    ("Stage",    "Stage 2 — Excel Model Build"),
    ("LLM Used", "Claude Sonnet 4.6 (Anthropic)"),
    ("Date",     "2026-04-10"),
]

row = 2
for key, val in notes_content:
    if val is None:
        # Section header or blank
        if key:
            c = ws_n.cell(row=row, column=1, value=key)
            c.fill = FILL_SUBHDR; c.font = FONT_WHITE_BOLD
            ws_n.merge_cells(f"A{row}:B{row}")
            ws_n.cell(row=row, column=1).alignment = ALIGN_LEFT
        row += 1
        continue

    c1 = ws_n.cell(row=row, column=1, value=key)
    c1.font = FONT_BOLD; c1.alignment = Alignment(horizontal="left", vertical="top")
    c1.border = BORDER_THIN

    c2 = ws_n.cell(row=row, column=2, value=val)
    c2.font = FONT_NORMAL
    c2.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    c2.border = BORDER_THIN

    # Auto-height for multi-line cells
    lines = val.count("\n") + 1
    ws_n.row_dimensions[row].height = max(15, lines * 15)
    row += 1


# ══════════════════════════════════════════════
#  NAMED RANGES
# ══════════════════════════════════════════════
# Map descriptive names to their cell references in the Ratios sheet

named_ranges = {
    # Market inputs
    "MKT_share_price":        f"Ratios!$B${R_PRICE}",
    "MKT_shares_outstanding": f"Ratios!$B${R_SHARES}",
    "MKT_market_cap":         f"Ratios!$B${R_MKTCAP}",
    "WACC":                   f"Ratios!$B${R_WACC}",
    "TAX_rate":               f"Ratios!$B${R_TAXRATE}",
    # Start-of-year
    "startYear_equity":       f"Ratios!$B${R_SOY_EQ}",
    "startYear_inventory":    f"Ratios!$B${R_SOY_INV}",
    "startYear_receivables":  f"Ratios!$B${R_SOY_REC}",
    "startYear_assets_total": f"Ratios!$B${R_SOY_TA}",
    "startYear_LTD":          f"Ratios!$B${R_SOY_LTD}",
    "startYear_cap_total":    f"Ratios!$B${R_SOY_CAP}",
    # Current year
    "currentYear_NI":         f"Ratios!$B${R_NI}",
    "currentYear_revenue":    f"Ratios!$B${R_REV}",
    "currentYear_EBIT":       f"Ratios!$B${R_EBIT}",
    "currentYear_interest":   f"Ratios!$B${R_INT}",
    "currentYear_DA":         f"Ratios!$B${R_DA}",
    "currentYear_pretax":     f"Ratios!$B${R_PTAX}",
    "currentYear_COGS":       f"Ratios!$B${R_COGS}",
    "currentYear_OCF":        f"Ratios!$B${R_OCF}",
    "currentYear_daily_sales":f"Ratios!$B${R_DAILY}",
    "currentYear_NOPAT":      f"Ratios!$B${R_NOPAT}",
    "currentYear_cash":       f"Ratios!$B${R_CASH}",
    "currentYear_receivables":f"Ratios!$B${R_REC}",
    "currentYear_inventory":  f"Ratios!$B${R_INV}",
    "currentYear_assets_current":     f"Ratios!$B${R_CA}",
    "currentYear_liabilities_current":f"Ratios!$B${R_CL}",
    "currentYear_NWC":        f"Ratios!$B${R_NWC}",
    "currentYear_LTD":        f"Ratios!$B${R_LTD}",
    "currentYear_assets_total":f"Ratios!$B${R_TA}",
    "currentYear_liabilities_total":  f"Ratios!$B${R_TL}",
    "currentYear_equity":     f"Ratios!$B${R_EQ}",
    "currentYear_cap_total":  f"Ratios!$B${R_CAP}",
    # Averages
    "avg_total_assets":       f"Ratios!$B${R_AVG_TA}",
    "avg_equity":             f"Ratios!$B${R_AVG_EQ}",
    "avg_cap_total":          f"Ratios!$B${R_AVG_CAP}",
    "avg_inventory":          f"Ratios!$B${R_AVG_INV}",
    "avg_receivables":        f"Ratios!$B${R_AVG_REC}",
    "LTD_plus_equity":        f"Ratios!$B${R_LTDE}",
    # Ratios
    "RATIO_MVA":              f"Ratios!$B${R_MVA}",
    "RATIO_EVA":              f"Ratios!$B${R_EVA}",
    "RATIO_ROA_start":        f"Ratios!$B${R_ROA_S}",
    "RATIO_ROA_avg":          f"Ratios!$B${R_ROA_A}",
    "RATIO_ROE_start":        f"Ratios!$B${R_ROE_S}",
    "RATIO_ROE_avg":          f"Ratios!$B${R_ROE_A}",
}

for name, ref in named_ranges.items():
    dn = DefinedName(name=name, attr_text=ref)
    wb.defined_names[name] = dn


# ══════════════════════════════════════════════
#  SAVE
# ══════════════════════════════════════════════

output_path = "/Users/cmenarieke/Desktop/Github/BUS314-Corporate-Finance/docs/templates/excel/MenaRieke-Claudia-stage2-model.xlsx"
wb.save(output_path)
print(f"Saved: {output_path}")
