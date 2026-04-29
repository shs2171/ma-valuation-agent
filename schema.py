"""Shared schema for input template / reader / model.

Keeps row labels and ordering in one place so the template generator,
sample data filler, input reader, and output model all agree on the
structure of the input file.
"""

YEARS = ["FY2023", "FY2024", "FY2025"]
PROJ_YEARS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
ALL_YEARS = YEARS + PROJ_YEARS

# ---------- Per-year sections (one column per historical year) ----------
INCOME_ROWS = [
    "Revenue",
    "COGS",
    "Gross Profit",
    "SG&A",
    "D&A",
    "EBIT",
    "Interest Expense",
    "EBT",
    "Taxes",
    "Net Income",
]
BS_ROWS = [
    "Cash",
    "Accounts Receivable",
    "Inventory",
    "PP&E (net)",
    "Total Assets",
    "Accounts Payable",
    "Total Debt",
    "Shareholders Equity",
]
CF_ROWS = [
    "Net Income",
    "D&A",
    "Change in Working Capital",
    "CapEx",
    "Free Cash Flow",
]
WC_ROWS = [
    "DSO (Days Sales Outstanding)",
    "DIO (Days Inventory Outstanding)",
    "DPO (Days Payable Outstanding)",
    "Net Working Capital",
    "NWC as % of Revenue",
]

PER_YEAR_SECTIONS = [
    ("INCOME STATEMENT", INCOME_ROWS),
    ("BALANCE SHEET", BS_ROWS),
    ("CASH FLOW STATEMENT", CF_ROWS),
    ("WORKING CAPITAL DRIVERS", WC_ROWS),
]

# ---------- Scalar sections (single value, plus instruction note) ----------
DEBT_ROWS = [
    ("Senior Debt Rate", "pct", "Annual interest rate on senior debt (decimal, e.g. 0.065 = 6.5%)"),
    ("Sub Debt Rate", "pct", "Annual interest rate on subordinated debt (decimal, e.g. 0.10 = 10%)"),
    ("Target Debt/Equity", "ratio", "Target capital structure debt-to-equity ratio (e.g. 1.0)"),
    ("Mandatory Amortization %", "pct", "% of opening debt repaid each year (decimal, e.g. 0.05 = 5%)"),
]
VAL_ROWS = [
    ("WACC", "pct", "Weighted Average Cost of Capital (decimal, e.g. 0.10 = 10%)"),
    ("Terminal Growth Rate", "pct", "Perpetuity growth rate (decimal, e.g. 0.025 = 2.5%)"),
    ("Exit Multiple", "x", "EV/EBITDA exit multiple for terminal value (e.g. 8.5)"),
    ("Tax Rate", "pct", "Corporate effective tax rate (decimal, e.g. 0.25 = 25%)"),
    ("Shares Outstanding", "num", "Diluted shares outstanding in millions"),
]

SCALAR_SECTIONS = [
    ("DEBT ASSUMPTIONS", DEBT_ROWS),
    ("VALUATION ASSUMPTIONS", VAL_ROWS),
]


def compute_input_layout():
    """Return dict mapping logical position keys -> 0-indexed row in input sheet.

    Keys:
      ("__section__", section_name) -> row of the section header
      ("__year_header__",)          -> row of the FY column headers
      (section_name, label)         -> row of a data label
    """
    layout = {}
    row = 0
    layout[("__title__",)] = row
    row += 2  # blank line then year header
    layout[("__year_header__",)] = row
    row += 2  # blank line then first section

    for section, rows in PER_YEAR_SECTIONS:
        layout[("__section__", section)] = row
        row += 1
        for label in rows:
            layout[(section, label)] = row
            row += 1
        row += 1

    for section, rows in SCALAR_SECTIONS:
        layout[("__section__", section)] = row
        row += 1
        for label, _fmt, _desc in rows:
            layout[(section, label)] = row
            row += 1
        row += 1

    return layout
