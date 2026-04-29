"""Generate the blank input template and the sample-data input file."""
from pathlib import Path

import xlsxwriter

from schema import (
    PER_YEAR_SECTIONS,
    SCALAR_SECTIONS,
    YEARS,
    compute_input_layout,
)

LABEL_COL = 0       # column A
DATA_COL_START = 1  # column B
INSTR_COL = DATA_COL_START + len(YEARS) + 1  # column F (after years + a gap)


def _formats(wb):
    return {
        "title": wb.add_format({
            "bold": True, "font_size": 16, "font_color": "white",
            "bg_color": "#1F3864", "align": "left", "valign": "vcenter",
        }),
        "section": wb.add_format({
            "bold": True, "font_color": "white", "bg_color": "#1F3864",
            "align": "left", "valign": "vcenter", "border": 1,
        }),
        "section_year": wb.add_format({
            "bold": True, "font_color": "white", "bg_color": "#1F3864",
            "align": "center", "valign": "vcenter", "border": 1,
        }),
        "year_header": wb.add_format({
            "bold": True, "bg_color": "#D9E1F2", "align": "center",
            "border": 1,
        }),
        "label": wb.add_format({"align": "left", "indent": 1}),
        "input_num": wb.add_format({
            "bg_color": "#FFF2CC", "border": 1, "num_format": "#,##0.0",
            "align": "right",
        }),
        "input_pct": wb.add_format({
            "bg_color": "#FFF2CC", "border": 1, "num_format": "0.00%",
            "align": "right",
        }),
        "input_x": wb.add_format({
            "bg_color": "#FFF2CC", "border": 1, "num_format": "0.0\"x\"",
            "align": "right",
        }),
        "input_ratio": wb.add_format({
            "bg_color": "#FFF2CC", "border": 1, "num_format": "0.00",
            "align": "right",
        }),
        "instr": wb.add_format({
            "italic": True, "font_color": "#595959", "font_size": 10,
        }),
        "instr_header": wb.add_format({
            "bold": True, "italic": True, "font_color": "#595959",
            "bg_color": "#D9E1F2", "align": "left",
        }),
    }


def _input_format_for(fmt_kind, fmts):
    return {
        "pct": fmts["input_pct"],
        "x": fmts["input_x"],
        "ratio": fmts["input_ratio"],
        "num": fmts["input_num"],
    }.get(fmt_kind, fmts["input_num"])


def _write_skeleton(ws, fmts, layout):
    ws.set_column(LABEL_COL, LABEL_COL, 36)
    for c in range(DATA_COL_START, DATA_COL_START + len(YEARS)):
        ws.set_column(c, c, 14)
    ws.set_column(INSTR_COL, INSTR_COL, 70)

    title_row = layout[("__title__",)]
    ws.merge_range(title_row, 0, title_row, INSTR_COL,
                   "M&A VALUATION AGENT — INPUT TEMPLATE", fmts["title"])
    ws.set_row(title_row, 26)

    yr_row = layout[("__year_header__",)]
    ws.write(yr_row, LABEL_COL, "Line item", fmts["year_header"])
    for i, y in enumerate(YEARS):
        ws.write(yr_row, DATA_COL_START + i, y, fmts["year_header"])
    ws.write(yr_row, INSTR_COL, "Notes / units", fmts["instr_header"])

    # Per-year sections
    for section, rows in PER_YEAR_SECTIONS:
        sec_row = layout[("__section__", section)]
        ws.write(sec_row, LABEL_COL, section, fmts["section"])
        for c in range(DATA_COL_START, DATA_COL_START + len(YEARS)):
            ws.write_blank(sec_row, c, None, fmts["section_year"])
        ws.write_blank(sec_row, INSTR_COL, None, fmts["section"])

        for label in rows:
            r = layout[(section, label)]
            ws.write(r, LABEL_COL, label, fmts["label"])
            for c in range(DATA_COL_START, DATA_COL_START + len(YEARS)):
                ws.write_blank(r, c, None, fmts["input_num"])
            ws.write(r, INSTR_COL, _instruction_for(section, label), fmts["instr"])

    # Scalar sections
    for section, rows in SCALAR_SECTIONS:
        sec_row = layout[("__section__", section)]
        ws.write(sec_row, LABEL_COL, section, fmts["section"])
        for c in range(DATA_COL_START, DATA_COL_START + len(YEARS)):
            ws.write_blank(sec_row, c, None, fmts["section_year"])
        ws.write_blank(sec_row, INSTR_COL, None, fmts["section"])

        for label, fmt_kind, desc in rows:
            r = layout[(section, label)]
            ws.write(r, LABEL_COL, label, fmts["label"])
            cell_fmt = _input_format_for(fmt_kind, fmts)
            ws.write_blank(r, DATA_COL_START, None, cell_fmt)
            for c in range(DATA_COL_START + 1, DATA_COL_START + len(YEARS)):
                ws.write_blank(r, c, None, fmts["label"])
            ws.write(r, INSTR_COL, desc, fmts["instr"])

    ws.set_zoom(110)
    ws.freeze_panes(layout[("__year_header__",)] + 1, 1)


def _instruction_for(section, label):
    """Return per-row instruction text for the per-year sections."""
    base = {
        "Revenue": "Top-line net revenue ($mm)",
        "COGS": "Cost of goods sold ($mm), positive value",
        "Gross Profit": "Should equal Revenue - COGS",
        "SG&A": "Selling, general & admin expense ($mm)",
        "D&A": "Depreciation & amortization ($mm)",
        "EBIT": "Should equal Gross Profit - SG&A - D&A",
        "Interest Expense": "Net interest paid ($mm)",
        "EBT": "Earnings before tax ($mm)",
        "Taxes": "Income tax expense ($mm)",
        "Net Income": "Net income to common ($mm)",
        "Cash": "Cash & equivalents at period end ($mm)",
        "Accounts Receivable": "Trade A/R at period end ($mm)",
        "Inventory": "Inventory at period end ($mm)",
        "PP&E (net)": "Net property, plant & equipment ($mm)",
        "Total Assets": "Sum of all assets ($mm)",
        "Accounts Payable": "Trade A/P at period end ($mm)",
        "Total Debt": "Senior + sub debt at period end ($mm)",
        "Shareholders Equity": "Book equity at period end ($mm)",
        "Change in Working Capital": "Increase = use of cash (negative)",
        "CapEx": "Capital expenditure, positive value ($mm)",
        "Free Cash Flow": "Reported unlevered FCF ($mm)",
        "DSO (Days Sales Outstanding)": "Days, between 1-365",
        "DIO (Days Inventory Outstanding)": "Days, between 1-365",
        "DPO (Days Payable Outstanding)": "Days, between 1-365",
        "Net Working Capital": "AR + Inventory - AP ($mm)",
        "NWC as % of Revenue": "Decimal (e.g. 0.12 = 12%)",
    }
    return base.get(label, "")


# ---------- Public entry points ----------

def write_template(path: Path):
    """Write a blank input_template.xlsx ready for analyst data entry."""
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Inputs")
    fmts = _formats(wb)
    layout = compute_input_layout()
    _write_skeleton(ws, fmts, layout)
    wb.close()


def write_sample(path: Path):
    """Write input_template populated with realistic mid-market sample data."""
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Inputs")
    fmts = _formats(wb)
    layout = compute_input_layout()
    _write_skeleton(ws, fmts, layout)
    _fill_sample(ws, fmts, layout)
    wb.close()


# ---------- Sample data ----------
# Mid-market manufacturer, ~$580mm FY2025 revenue, ~15% growth, ~53% GM, $130mm debt.
# All $mm.
SAMPLE_DATA = {
    "INCOME STATEMENT": {
        "Revenue":          [438.0,  504.0,  580.0],
        "COGS":             [206.0,  237.0,  273.0],   # ~53% GM
        "Gross Profit":     [232.0,  267.0,  307.0],
        "SG&A":             [123.0,  140.0,  159.0],   # ~28% of rev
        "D&A":              [ 18.0,   21.0,   24.0],
        "EBIT":             [ 91.0,  106.0,  124.0],
        "Interest Expense": [  9.5,    9.8,   10.4],
        "EBT":              [ 81.5,   96.2,  113.6],
        "Taxes":            [ 20.4,   24.0,   28.4],   # ~25%
        "Net Income":       [ 61.1,   72.2,   85.2],
    },
    "BALANCE SHEET": {
        "Cash":                [ 22.0,  31.0,  44.0],
        "Accounts Receivable": [ 54.0,  62.0,  72.0],   # ~45 DSO
        "Inventory":           [ 45.0,  52.0,  60.0],   # ~80 DIO
        "PP&E (net)":          [110.0, 124.0, 142.0],
        "Total Assets":        [231.0, 269.0, 318.0],
        "Accounts Payable":    [ 28.0,  33.0,  38.0],   # ~50 DPO
        "Total Debt":          [120.0, 125.0, 130.0],
        "Shareholders Equity": [ 83.0, 111.0, 150.0],
    },
    "CASH FLOW STATEMENT": {
        "Net Income":               [ 61.1,  72.2,  85.2],
        "D&A":                      [ 18.0,  21.0,  24.0],
        "Change in Working Capital":[ -8.0,  -9.0, -11.0],
        "CapEx":                    [ 26.0,  35.0,  42.0],
        "Free Cash Flow":           [ 45.1,  49.2,  56.2],
    },
    "WORKING CAPITAL DRIVERS": {
        "DSO (Days Sales Outstanding)":   [45.0, 45.0, 45.3],
        "DIO (Days Inventory Outstanding)":[79.7, 80.1, 80.2],
        "DPO (Days Payable Outstanding)": [49.6, 50.8, 50.8],
        "Net Working Capital":            [71.0, 81.0, 94.0],
        "NWC as % of Revenue":            [0.162, 0.161, 0.162],
    },
}

SAMPLE_SCALARS = {
    "DEBT ASSUMPTIONS": {
        "Senior Debt Rate":         0.065,
        "Sub Debt Rate":            0.105,
        "Target Debt/Equity":       0.85,
        "Mandatory Amortization %": 0.05,
    },
    "VALUATION ASSUMPTIONS": {
        "WACC":                 0.105,
        "Terminal Growth Rate": 0.025,
        "Exit Multiple":        8.5,
        "Tax Rate":             0.25,
        "Shares Outstanding":   25.0,
    },
}


def _fill_sample(ws, fmts, layout):
    """Overwrite the blank input cells with realistic sample numbers."""
    # Per-year values
    for section, rows in PER_YEAR_SECTIONS:
        for label in rows:
            r = layout[(section, label)]
            values = SAMPLE_DATA[section][label]
            # Pick format: percentage rows get pct format
            if "%" in label:
                cell_fmt = fmts["input_pct"]
            else:
                cell_fmt = fmts["input_num"]
            for i, v in enumerate(values):
                ws.write_number(r, DATA_COL_START + i, v, cell_fmt)

    # Scalar values (single column B)
    for section, rows in SCALAR_SECTIONS:
        for label, fmt_kind, _desc in rows:
            r = layout[(section, label)]
            v = SAMPLE_SCALARS[section][label]
            cell_fmt = _input_format_for(fmt_kind, fmts)
            ws.write_number(r, DATA_COL_START, v, cell_fmt)
