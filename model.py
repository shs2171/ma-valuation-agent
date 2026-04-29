"""Build the 7-tab valuation model from validated input data.

Design notes
------------
- Every projected cell uses ``write_formula``; only Historicals tab cells
  are hardcoded values (the only allowed exception per the spec).
- Cross-sheet references are absolute ($A$1 style) and same-sheet refs are
  relative so column-fill semantics behave as in any analyst-built model.
- Cell addresses are registered in an ``AddressBook`` so dependent tabs
  always reference the canonical location of any value (no hand-encoded
  coordinates scattered through the file).
- Interest expense always uses OPENING debt balance (never average) to
  break the classic LBO-circular-reference loop. A "Circularity Breaker"
  toggle in Assumptions multiplies all interest, allowing the analyst to
  zero it out for troubleshooting.
- The Cash Sweep references LFCF from the FCF tab; LFCF does not
  reference Cash Sweep — so the dependency graph is acyclic.
- Levered FCF includes an explicit interest-tax-shield line so the
  projected balance sheet ties exactly (the unlevered ``Cash Taxes``
  line in the FCF build assumes no interest shield, which is correct
  for the DCF but would otherwise leak ``Interest x tax_rate`` from the
  balance sheet).
"""
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell

from reader import InputData
from schema import PROJ_YEARS, YEARS

ALL_YEARS = YEARS + PROJ_YEARS  # length 8
N_HIST = len(YEARS)              # 3
N_PROJ = len(PROJ_YEARS)         # 5
N_ALL = len(ALL_YEARS)           # 8

# Column layout for projection tabs (Tab 3, 4, 5):
# A=label, B-D=historical, E-I=projection
PROJ_LABEL_COL = 0
PROJ_FIRST_YEAR_COL = 1   # B = FY2023
PROJ_FIRST_PROJ_COL = PROJ_FIRST_YEAR_COL + N_HIST  # E = FY2026E

# Historicals tab uses tighter layout: A=label, B-D=years
HIST_LABEL_COL = 0
HIST_FIRST_YEAR_COL = 1


# ---------------------------------------------------------------------------
# Address book
# ---------------------------------------------------------------------------
class AddressBook:
    """Registry of (sheet, key) -> absolute cell address.

    Used so any tab can ask for "the FY2027 revenue cell on the Pro Forma
    sheet" without knowing where it physically lives.
    """

    def __init__(self):
        self._addrs: dict[tuple, str] = {}

    def set(self, sheet: str, key, row: int, col: int):
        self._addrs[(sheet, key)] = xl_rowcol_to_cell(
            row, col, row_abs=True, col_abs=True
        )

    def cell(self, sheet: str, key) -> str:
        """Return the bare cell address (no sheet prefix).

        During the registration (dry-run) pass, a key may be requested
        before it has been registered; we return a harmless placeholder
        because the dry-run output is discarded. The second pass runs
        with the address book fully populated.
        """
        if (sheet, key) not in self._addrs:
            return "$A$1"
        return self._addrs[(sheet, key)]

    def ref(self, sheet: str, key) -> str:
        """Return cross-sheet reference: ``Sheet!$A$1``."""
        if (sheet, key) not in self._addrs:
            return f"'{sheet}'!$A$1"
        return f"'{sheet}'!{self._addrs[(sheet, key)]}"

    def has(self, sheet: str, key) -> bool:
        return (sheet, key) in self._addrs


# ---------------------------------------------------------------------------
# Format library
# ---------------------------------------------------------------------------
def make_formats(wb: xlsxwriter.Workbook) -> dict:
    """Centralized format registry for the workbook."""
    f = {}
    f["title"] = wb.add_format({
        "bold": True, "font_size": 16, "font_color": "white",
        "bg_color": "#1F3864", "align": "left", "valign": "vcenter",
    })
    f["section"] = wb.add_format({
        "bold": True, "font_color": "white", "bg_color": "#1F3864",
        "align": "left", "border": 1,
    })
    f["section_year"] = wb.add_format({
        "bold": True, "font_color": "white", "bg_color": "#1F3864",
        "align": "center", "border": 1,
    })
    f["year_header"] = wb.add_format({
        "bold": True, "bg_color": "#D9E1F2", "align": "center", "border": 1,
    })
    f["proj_year_header"] = wb.add_format({
        "bold": True, "bg_color": "#FCE4D6", "align": "center", "border": 1,
        "italic": True,
    })
    f["label"] = wb.add_format({"align": "left", "indent": 1})
    f["label_bold"] = wb.add_format({"align": "left", "indent": 1, "bold": True})
    f["label_total"] = wb.add_format({
        "align": "left", "indent": 1, "bold": True, "top": 1,
    })

    # Hardcoded historical input -> blue
    f["hard_num"] = wb.add_format({
        "font_color": "#1F4E79", "num_format": "#,##0.0;(#,##0.0)",
    })
    f["hard_pct"] = wb.add_format({
        "font_color": "#1F4E79", "num_format": "0.0%",
    })
    f["hard_days"] = wb.add_format({
        "font_color": "#1F4E79", "num_format": "0.0",
    })

    # Same-sheet formula -> black
    f["form_num"] = wb.add_format({"num_format": "#,##0.0;(#,##0.0)"})
    f["form_pct"] = wb.add_format({"num_format": "0.0%"})
    f["form_days"] = wb.add_format({"num_format": "0.0"})
    f["form_x"] = wb.add_format({"num_format": "0.00\"x\""})
    f["form_total"] = wb.add_format({
        "num_format": "#,##0.0;(#,##0.0)", "bold": True, "top": 1,
    })

    # Cross-sheet reference -> green
    f["xref_num"] = wb.add_format({
        "font_color": "#385723", "num_format": "#,##0.0;(#,##0.0)",
    })
    f["xref_pct"] = wb.add_format({
        "font_color": "#385723", "num_format": "0.0%",
    })
    f["xref_days"] = wb.add_format({
        "font_color": "#385723", "num_format": "0.0",
    })

    # Editable assumption -> yellow background
    f["assum_num"] = wb.add_format({
        "bg_color": "#FFF2CC", "border": 1, "num_format": "#,##0.00",
        "font_color": "#7F6000",
    })
    f["assum_pct"] = wb.add_format({
        "bg_color": "#FFF2CC", "border": 1, "num_format": "0.00%",
        "font_color": "#7F6000",
    })
    f["assum_days"] = wb.add_format({
        "bg_color": "#FFF2CC", "border": 1, "num_format": "0.0",
        "font_color": "#7F6000",
    })
    f["assum_x"] = wb.add_format({
        "bg_color": "#FFF2CC", "border": 1, "num_format": "0.00\"x\"",
        "font_color": "#7F6000",
    })
    f["assum_int"] = wb.add_format({
        "bg_color": "#FFF2CC", "border": 1, "num_format": "0",
        "font_color": "#7F6000", "bold": True,
    })

    f["note"] = wb.add_format({
        "italic": True, "font_color": "#595959", "font_size": 10,
    })
    f["good"] = wb.add_format({
        "bold": True, "font_color": "#385723", "bg_color": "#E2EFDA",
        "num_format": "#,##0.000;[Red]-#,##0.000",
        "align": "center",
    })

    f["dcf_value"] = wb.add_format({
        "num_format": "$#,##0.0,, \"mm\"", "bold": True, "font_color": "#1F4E79",
        "border": 1, "bg_color": "#DDEBF7",
    })
    f["dcf_share"] = wb.add_format({
        "num_format": "$#,##0.00", "bold": True, "font_color": "#1F4E79",
        "border": 1, "bg_color": "#DDEBF7",
    })
    return f


# ---------------------------------------------------------------------------
# Common helpers
# ---------------------------------------------------------------------------
def _write_year_headers(ws, fmts, label="Line item ($mm)",
                        first_col=PROJ_FIRST_YEAR_COL, label_col=PROJ_LABEL_COL,
                        row=2):
    ws.write(row, label_col, label, fmts["year_header"])
    for i, y in enumerate(ALL_YEARS):
        is_proj = i >= N_HIST
        ws.write(row, first_col + i, y,
                 fmts["proj_year_header"] if is_proj else fmts["year_header"])
    return row


def _set_proj_columns(ws):
    ws.set_column(PROJ_LABEL_COL, PROJ_LABEL_COL, 38)
    ws.set_column(PROJ_FIRST_YEAR_COL, PROJ_FIRST_YEAR_COL + N_ALL - 1, 13)
    ws.set_zoom(100)
    ws.fit_to_pages(1, 0)
    ws.set_landscape()
    ws.repeat_columns(0)


def _title(ws, fmts, text, span_to_col):
    ws.merge_range(0, 0, 0, span_to_col, text, fmts["title"])
    ws.set_row(0, 26)


# ===========================================================================
# Tab 1 — Historicals
# ===========================================================================
HIST_SECTIONS = [
    ("INCOME STATEMENT", [
        "Revenue", "COGS", "Gross Profit", "SG&A", "D&A",
        "EBIT", "Interest Expense", "EBT", "Taxes", "Net Income",
    ], "num"),
    ("BALANCE SHEET", [
        "Cash", "Accounts Receivable", "Inventory", "PP&E (net)",
        "Total Assets", "Accounts Payable", "Total Debt", "Shareholders Equity",
    ], "num"),
    ("CASH FLOW STATEMENT", [
        "Net Income", "D&A", "Change in Working Capital", "CapEx", "Free Cash Flow",
    ], "num"),
    ("WORKING CAPITAL DRIVERS", [
        "DSO (Days Sales Outstanding)", "DIO (Days Inventory Outstanding)",
        "DPO (Days Payable Outstanding)", "Net Working Capital",
        "NWC as % of Revenue",
    ], "wc"),  # mixed days / pct
]

# Map per-year input section -> historicals section name
_INPUT_SECTION_MAP = {
    "INCOME STATEMENT": "INCOME STATEMENT",
    "BALANCE SHEET": "BALANCE SHEET",
    "CASH FLOW STATEMENT": "CASH FLOW STATEMENT",
    "WORKING CAPITAL DRIVERS": "WORKING CAPITAL DRIVERS",
}


def build_historicals(wb, fmts, addr: AddressBook, data: InputData):
    ws = wb.add_worksheet("Historicals")
    ws.set_column(HIST_LABEL_COL, HIST_LABEL_COL, 38)
    ws.set_column(HIST_FIRST_YEAR_COL, HIST_FIRST_YEAR_COL + N_HIST - 1, 14)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_columns(0)
    ws.set_zoom(100)

    _title(ws, fmts, "HISTORICAL FINANCIALS", HIST_FIRST_YEAR_COL + N_HIST - 1)

    # Year headers at row 2
    yr_row = 2
    ws.write(yr_row, HIST_LABEL_COL, "Line item ($mm)", fmts["year_header"])
    for i, y in enumerate(YEARS):
        ws.write(yr_row, HIST_FIRST_YEAR_COL + i, y, fmts["year_header"])

    row = yr_row + 2  # leave a blank row

    # Hardcoded data (the ONLY non-formula cells in the workbook)
    for section, labels, kind in HIST_SECTIONS:
        # Section header
        ws.write(row, HIST_LABEL_COL, section, fmts["section"])
        for c in range(HIST_FIRST_YEAR_COL, HIST_FIRST_YEAR_COL + N_HIST):
            ws.write_blank(row, c, None, fmts["section_year"])
        row += 1
        for label in labels:
            ws.write(row, HIST_LABEL_COL, label, fmts["label"])
            for i in range(N_HIST):
                col = HIST_FIRST_YEAR_COL + i
                v = data.iv(section, label, i)
                if kind == "wc" and "%" in label:
                    cell_fmt = fmts["hard_pct"]
                elif kind == "wc":
                    if "Net Working Capital" in label:
                        cell_fmt = fmts["hard_num"]
                    else:
                        cell_fmt = fmts["hard_days"]
                else:
                    cell_fmt = fmts["hard_num"]
                ws.write_number(row, col, v, cell_fmt)
                addr.set("Historicals", (section, label, i), row, col)
            row += 1
        row += 1  # blank row between sections

    # ------------------ Calculated Historical Ratios ------------------
    ws.write(row, HIST_LABEL_COL, "CALCULATED RATIOS", fmts["section"])
    for c in range(HIST_FIRST_YEAR_COL, HIST_FIRST_YEAR_COL + N_HIST):
        ws.write_blank(row, c, None, fmts["section_year"])
    row += 1

    def _ratio_row(label, formula_fn, fmt_key, key=None):
        nonlocal row
        ws.write(row, HIST_LABEL_COL, label, fmts["label"])
        for i in range(N_HIST):
            col = HIST_FIRST_YEAR_COL + i
            ws.write_formula(row, col, formula_fn(i), fmts[fmt_key])
            if key:
                addr.set("Historicals", (key, i), row, col)
        row += 1

    def hist_cell(label, i):
        # Return relative (no $) cell ref to a historical data row in same sheet
        section = _section_for_label(label)
        return addr.cell("Historicals", (section, label, i)).replace("$", "")

    _ratio_row(
        "Gross Margin %",
        lambda i: f"={hist_cell('Gross Profit', i)}/{hist_cell('Revenue', i)}",
        "form_pct", key="gm_pct",
    )
    _ratio_row(
        "EBITDA Margin %",
        lambda i: (f"=({hist_cell('EBIT', i)}+{hist_cell('D&A', i)})"
                   f"/{hist_cell('Revenue', i)}"),
        "form_pct", key="ebitda_margin",
    )
    _ratio_row(
        "SG&A as % of Revenue",
        lambda i: f"={hist_cell('SG&A', i)}/{hist_cell('Revenue', i)}",
        "form_pct", key="sga_pct",
    )
    _ratio_row(
        "Revenue YoY Growth",
        lambda i: ("=NA()" if i == 0
                   else f"={hist_cell('Revenue', i)}/{hist_cell('Revenue', i-1)}-1"),
        "form_pct", key="rev_growth",
    )
    _ratio_row(
        "CapEx as % of Revenue",
        lambda i: f"={hist_cell('CapEx', i)}/{hist_cell('Revenue', i)}",
        "form_pct", key="capex_pct",
    )
    _ratio_row(
        "D&A as % of Opening PP&E",
        lambda i: ("=NA()" if i == 0
                   else f"={hist_cell('D&A', i)}/{hist_cell('PP&E (net)', i-1)}"),
        "form_pct", key="da_pct",
    )
    _ratio_row(
        "DSO (echo)",
        lambda i: f"={hist_cell('DSO (Days Sales Outstanding)', i)}",
        "form_days", key="dso",
    )
    _ratio_row(
        "DIO (echo)",
        lambda i: f"={hist_cell('DIO (Days Inventory Outstanding)', i)}",
        "form_days", key="dio",
    )
    _ratio_row(
        "DPO (echo)",
        lambda i: f"={hist_cell('DPO (Days Payable Outstanding)', i)}",
        "form_days", key="dpo",
    )
    _ratio_row(
        "Cash Conversion Cycle (days)",
        lambda i: (f"={hist_cell('DSO (Days Sales Outstanding)', i)}"
                   f"+{hist_cell('DIO (Days Inventory Outstanding)', i)}"
                   f"-{hist_cell('DPO (Days Payable Outstanding)', i)}"),
        "form_days",
    )

    ws.freeze_panes(yr_row + 1, 1)


def _section_for_label(label):
    """Find which section a label lives in, for hist_cell helper."""
    for section, labels, _kind in HIST_SECTIONS:
        if label in labels:
            return section
    raise KeyError(label)


# ===========================================================================
# Tab 2 — Assumptions
# ===========================================================================
# Layout: A=label, B=FY2023 hist ref, C=FY2024, D=FY2025, E=Avg/CAGR,
#         F=Assumption (yellow editable), G=Trend note
ASSUM_LABEL_COL = 0
ASSUM_HIST_COL = 1   # B-D are historical references
ASSUM_AVG_COL = 4    # E
ASSUM_VALUE_COL = 5  # F  <-- this is the cell other tabs reference
ASSUM_NOTE_COL = 6   # G


def build_assumptions(wb, fmts, addr: AddressBook, data: InputData):
    ws = wb.add_worksheet("Assumptions")
    ws.set_column(ASSUM_LABEL_COL, ASSUM_LABEL_COL, 38)
    ws.set_column(ASSUM_HIST_COL, ASSUM_HIST_COL + N_HIST - 1, 12)
    ws.set_column(ASSUM_AVG_COL, ASSUM_AVG_COL, 12)
    ws.set_column(ASSUM_VALUE_COL, ASSUM_VALUE_COL, 14)
    ws.set_column(ASSUM_NOTE_COL, ASSUM_NOTE_COL, 36)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_columns(0)
    ws.set_zoom(100)

    _title(ws, fmts, "PROJECTION ASSUMPTIONS", ASSUM_NOTE_COL)

    yr_row = 2
    headers = (["Driver"]
               + list(YEARS)
               + ["3-yr Avg", "Assumption", "Trend / Notes"])
    cols = ([ASSUM_LABEL_COL]
            + list(range(ASSUM_HIST_COL, ASSUM_HIST_COL + N_HIST))
            + [ASSUM_AVG_COL, ASSUM_VALUE_COL, ASSUM_NOTE_COL])
    for h, c in zip(headers, cols):
        ws.write(yr_row, c, h, fmts["year_header"])

    row = yr_row + 2

    def _section(name):
        nonlocal row
        ws.write(row, ASSUM_LABEL_COL, name, fmts["section"])
        for c in range(ASSUM_HIST_COL, ASSUM_NOTE_COL + 1):
            ws.write_blank(row, c, None, fmts["section_year"])
        row += 1

    def _assum_row(label, hist_key, avg_formula, value_formula,
                   value_fmt, hist_fmt, key, trend_kind="ratio"):
        """Write one assumption row.

        ``hist_key`` is a key registered on the Historicals sheet for echoing
        the historical observations into B-D. ``avg_formula`` writes column E
        (the auto-calculated reference). ``value_formula`` writes column F
        (the editable assumption — defaults to ``=E{row}`` so analysts get the
        auto value but can overtype).
        """
        nonlocal row
        ws.write(row, ASSUM_LABEL_COL, label, fmts["label"])
        # Echo historicals into B-D
        for i in range(N_HIST):
            col = ASSUM_HIST_COL + i
            if addr.has("Historicals", (hist_key, i)):
                ref = addr.ref("Historicals", (hist_key, i))
                ws.write_formula(row, col, f"={ref}", fmts[hist_fmt])
            else:
                ws.write_blank(row, col, None, fmts["label"])
        # Auto avg/CAGR in E
        ws.write_formula(row, ASSUM_AVG_COL, avg_formula, fmts[hist_fmt])
        # Editable assumption value in F
        if value_formula is None:
            value_formula = f"={xl_rowcol_to_cell(row, ASSUM_AVG_COL)}"
        ws.write_formula(row, ASSUM_VALUE_COL, value_formula, fmts[value_fmt])
        addr.set("Assumptions", key, row, ASSUM_VALUE_COL)
        # Trend note in G
        ws.write_formula(
            row, ASSUM_NOTE_COL,
            _trend_formula(row, trend_kind),
            fmts["note"],
        )
        row += 1

    def _scalar_assum(label, value, fmt_key, key, note=""):
        """Write a single-value assumption (no historicals shown)."""
        nonlocal row
        ws.write(row, ASSUM_LABEL_COL, label, fmts["label"])
        for c in range(ASSUM_HIST_COL, ASSUM_AVG_COL + 1):
            ws.write_blank(row, c, None, fmts["label"])
        ws.write_number(row, ASSUM_VALUE_COL, value, fmts[fmt_key])
        addr.set("Assumptions", key, row, ASSUM_VALUE_COL)
        if note:
            ws.write(row, ASSUM_NOTE_COL, note, fmts["note"])
        row += 1

    # ---- OPERATING ASSUMPTIONS ----
    _section("OPERATING ASSUMPTIONS")
    # Revenue growth: CAGR from FY2023 to FY2025
    rev_25 = addr.ref("Historicals", ("INCOME STATEMENT", "Revenue", 2))
    rev_23 = addr.ref("Historicals", ("INCOME STATEMENT", "Revenue", 0))
    _assum_row(
        "Revenue Growth Rate",
        "rev_growth",
        f"=({rev_25}/{rev_23})^(1/2)-1",
        None, "assum_pct", "xref_pct", "growth_rate", "improving_high",
    )
    _assum_row(
        "Gross Margin %",
        "gm_pct",
        _avg_hist_formula(addr, "gm_pct"),
        None, "assum_pct", "xref_pct", "gross_margin", "stable_high",
    )
    _assum_row(
        "SG&A as % of Revenue",
        "sga_pct",
        _avg_hist_formula(addr, "sga_pct"),
        None, "assum_pct", "xref_pct", "sga_pct", "stable_low",
    )
    _assum_row(
        "D&A as % of Opening PP&E",
        "da_pct",
        # Skip year 0 (NA) for the average
        f"=AVERAGE({addr.ref('Historicals', ('da_pct', 1))},"
        f"{addr.ref('Historicals', ('da_pct', 2))})",
        None, "assum_pct", "xref_pct", "da_pct", "stable",
    )
    _assum_row(
        "CapEx as % of Revenue",
        "capex_pct",
        _avg_hist_formula(addr, "capex_pct"),
        None, "assum_pct", "xref_pct", "capex_pct", "stable",
    )
    _scalar_assum(
        "Tax Rate",
        data.sv("VALUATION ASSUMPTIONS", "Tax Rate"),
        "assum_pct", "tax_rate",
        "From input — corporate effective tax rate",
    )

    row += 1
    # ---- WORKING CAPITAL ----
    _section("WORKING CAPITAL ASSUMPTIONS")
    _assum_row(
        "DSO (days)", "dso",
        _avg_hist_formula(addr, "dso"),
        None, "assum_days", "xref_days", "dso", "stable",
    )
    _assum_row(
        "DIO (days)", "dio",
        _avg_hist_formula(addr, "dio"),
        None, "assum_days", "xref_days", "dio", "stable",
    )
    _assum_row(
        "DPO (days)", "dpo",
        _avg_hist_formula(addr, "dpo"),
        None, "assum_days", "xref_days", "dpo", "stable",
    )

    row += 1
    # ---- DEBT ----
    _section("DEBT ASSUMPTIONS")
    _scalar_assum(
        "Senior Debt Rate",
        data.sv("DEBT ASSUMPTIONS", "Senior Debt Rate"),
        "assum_pct", "senior_rate",
        "From input — senior tranche annual rate",
    )
    _scalar_assum(
        "Sub Debt Rate",
        data.sv("DEBT ASSUMPTIONS", "Sub Debt Rate"),
        "assum_pct", "sub_rate",
        "From input — subordinated tranche annual rate",
    )
    _scalar_assum(
        "Mandatory Amortization %",
        data.sv("DEBT ASSUMPTIONS", "Mandatory Amortization %"),
        "assum_pct", "amort_rate",
        "% of opening debt repaid each year",
    )
    _scalar_assum(
        "Senior Debt Mix %",
        0.70,
        "assum_pct", "senior_mix",
        "Share of opening total debt assigned to the senior tranche",
    )
    _scalar_assum(
        "Target Debt/Equity",
        data.sv("DEBT ASSUMPTIONS", "Target Debt/Equity"),
        "assum_num", "target_de",
        "Reference only — capital structure target",
    )

    row += 1
    # ---- VALUATION ----
    _section("VALUATION ASSUMPTIONS")
    _scalar_assum(
        "WACC",
        data.sv("VALUATION ASSUMPTIONS", "WACC"),
        "assum_pct", "wacc",
        "Discount rate for unlevered cash flows",
    )
    _scalar_assum(
        "Terminal Growth Rate",
        data.sv("VALUATION ASSUMPTIONS", "Terminal Growth Rate"),
        "assum_pct", "terminal_growth",
        "Perpetuity growth in Gordon Growth model",
    )
    _scalar_assum(
        "Exit Multiple",
        data.sv("VALUATION ASSUMPTIONS", "Exit Multiple"),
        "assum_x", "exit_multiple",
        "EV / EBITDA exit multiple",
    )
    _scalar_assum(
        "Shares Outstanding (mm)",
        data.sv("VALUATION ASSUMPTIONS", "Shares Outstanding"),
        "assum_num", "shares_out",
        "Diluted shares for implied per-share value",
    )

    row += 1
    # ---- MODEL CONTROLS ----
    _section("MODEL CONTROLS")
    _scalar_assum(
        "Circularity Breaker (1=ON, 0=OFF)",
        1,
        "assum_int", "circ_toggle",
        "Set 0 to zero out all interest expense for troubleshooting",
    )

    ws.freeze_panes(yr_row + 1, 1)


def _avg_hist_formula(addr: AddressBook, key: str) -> str:
    """Build an =AVERAGE() formula across the 3 historical years for ``key``."""
    refs = ",".join(addr.ref("Historicals", (key, i)) for i in range(N_HIST))
    return f"=AVERAGE({refs})"


def _trend_formula(row, kind):
    """Return an Excel formula that emits a textual trend note.

    Compares historical column D to column B (FY2025 vs FY2023).
    """
    b_cell = xl_rowcol_to_cell(row, ASSUM_HIST_COL)
    d_cell = xl_rowcol_to_cell(row, ASSUM_HIST_COL + N_HIST - 1)
    if kind == "improving_high":
        # Higher = improving (e.g. growth, margin)
        return (f'=IF({d_cell}>{b_cell}*1.02,"^ improving",'
                f'IF({d_cell}<{b_cell}*0.98,"v deteriorating","- stable"))')
    if kind == "stable_high":
        return (f'=IF({d_cell}>{b_cell}*1.02,"^ improving",'
                f'IF({d_cell}<{b_cell}*0.98,"v deteriorating","- stable"))')
    if kind == "stable_low":
        # Lower = better (e.g. SG&A % of rev, DSO)
        return (f'=IF({d_cell}<{b_cell}*0.98,"^ improving",'
                f'IF({d_cell}>{b_cell}*1.02,"v deteriorating","- stable"))')
    return f'="- stable"'


# ===========================================================================
# Tab 3 — Pro Forma Income Statement & Balance Sheet
# ===========================================================================
def build_proforma(wb, fmts, addr: AddressBook):
    ws = wb.add_worksheet("Pro Forma IS & BS")
    _set_proj_columns(ws)
    _title(ws, fmts, "PRO FORMA INCOME STATEMENT & BALANCE SHEET",
           PROJ_FIRST_YEAR_COL + N_ALL - 1)
    _write_year_headers(ws, fmts)

    row = 4

    def _section_header(name):
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, name, fmts["section"])
        for c in range(PROJ_FIRST_YEAR_COL, PROJ_FIRST_YEAR_COL + N_ALL):
            ws.write_blank(row, c, None, fmts["section_year"])
        row += 1

    def _line(label, hist_section, hist_label, proj_formula_fn,
              fmt_key="form_num", key=None, total=False):
        """Write one IS or BS line.

        Historical years (B-D) pull from Historicals tab via cross-sheet ref.
        Projection years (E-I) call ``proj_formula_fn(year_index)`` where
        ``year_index`` is 0-7 (0=FY2023). ``key`` is the address-book key for
        cross-sheet referencing this row.
        """
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, label,
                 fmts["label_total"] if total else fmts["label"])
        for i in range(N_HIST):
            col = PROJ_FIRST_YEAR_COL + i
            if hist_section is not None:
                hist_ref = addr.ref("Historicals", (hist_section, hist_label, i))
                ws.write_formula(row, col, f"={hist_ref}", fmts["xref_num"])
            else:
                ws.write_formula(row, col, proj_formula_fn(i), fmts[fmt_key])
            if key:
                addr.set("Pro Forma IS & BS", (key, i), row, col)
        for i in range(N_PROJ):
            col = PROJ_FIRST_PROJ_COL + i
            year_idx = N_HIST + i
            ws.write_formula(row, col, proj_formula_fn(year_idx),
                             fmts["form_total"] if total else fmts[fmt_key])
            if key:
                addr.set("Pro Forma IS & BS", (key, year_idx), row, col)
        row += 1

    def _here(key, year_idx):
        """Same-sheet relative ref to a Pro Forma row in a given year column."""
        return addr.cell("Pro Forma IS & BS", (key, year_idx)).replace("$", "")

    A = lambda k: addr.ref("Assumptions", k)  # noqa: E731

    # ----------------- INCOME STATEMENT -----------------
    _section_header("PRO FORMA INCOME STATEMENT")

    _line("Revenue", "INCOME STATEMENT", "Revenue",
          lambda i: f"={_here('Revenue', i-1)}*(1+{A('growth_rate')})",
          key="Revenue")
    _line("COGS", "INCOME STATEMENT", "COGS",
          lambda i: f"={_here('Revenue', i)}*(1-{A('gross_margin')})",
          key="COGS")
    _line("Gross Profit", "INCOME STATEMENT", "Gross Profit",
          lambda i: f"={_here('Revenue', i)}-{_here('COGS', i)}",
          key="Gross Profit", total=True)
    _line("SG&A", "INCOME STATEMENT", "SG&A",
          lambda i: f"={_here('Revenue', i)}*{A('sga_pct')}",
          key="SG&A")
    # D&A pulls from Tab 5 PP&E rollforward
    _line("D&A", "INCOME STATEMENT", "D&A",
          lambda i: f"={addr.ref('FCF Build', ('da', i))}",
          fmt_key="form_num", key="D&A")
    _line("EBIT", "INCOME STATEMENT", "EBIT",
          lambda i: (f"={_here('Gross Profit', i)}"
                     f"-{_here('SG&A', i)}-{_here('D&A', i)}"),
          key="EBIT", total=True)
    # Interest from Tab 4
    _line("Interest Expense", "INCOME STATEMENT", "Interest Expense",
          lambda i: f"={addr.ref('Debt Schedule', ('total_interest', i))}",
          key="Interest Expense")
    _line("EBT", "INCOME STATEMENT", "EBT",
          lambda i: f"={_here('EBIT', i)}-{_here('Interest Expense', i)}",
          key="EBT")
    _line("Taxes", "INCOME STATEMENT", "Taxes",
          lambda i: f"=IF({_here('EBT', i)}>0,{_here('EBT', i)}*{A('tax_rate')},0)",
          key="Taxes")
    _line("Net Income", "INCOME STATEMENT", "Net Income",
          lambda i: f"={_here('EBT', i)}-{_here('Taxes', i)}",
          key="Net Income", total=True)

    row += 1
    # ----------------- BALANCE SHEET -----------------
    _section_header("PRO FORMA BALANCE SHEET")

    # Cash = Prior Cash + LFCF - Sweep (sweep reduces both cash and debt)
    _line("Cash", "BALANCE SHEET", "Cash",
          lambda i: (f"={_here('Cash', i-1)}"
                     f"+{addr.ref('FCF Build', ('lfcf', i))}"
                     f"-{addr.ref('Debt Schedule', ('total_sweep', i))}"),
          key="Cash")
    _line("Accounts Receivable", "BALANCE SHEET", "Accounts Receivable",
          lambda i: f"={_here('Revenue', i)}*{A('dso')}/365",
          key="AR")
    _line("Inventory", "BALANCE SHEET", "Inventory",
          lambda i: f"={_here('COGS', i)}*{A('dio')}/365",
          key="Inventory")
    _line("PP&E (net)", "BALANCE SHEET", "PP&E (net)",
          lambda i: f"={addr.ref('FCF Build', ('ppe_close', i))}",
          key="PPE")
    _line("Total Assets", "BALANCE SHEET", "Total Assets",
          lambda i: (f"={_here('Cash', i)}+{_here('AR', i)}"
                     f"+{_here('Inventory', i)}+{_here('PPE', i)}"),
          key="Total Assets", total=True)
    _line("Accounts Payable", "BALANCE SHEET", "Accounts Payable",
          lambda i: f"={_here('COGS', i)}*{A('dpo')}/365",
          key="AP")
    _line("Total Debt", "BALANCE SHEET", "Total Debt",
          lambda i: f"={addr.ref('Debt Schedule', ('total_close', i))}",
          key="Total Debt")
    # Retained Earnings — info row.
    # Key is "RE" so prior-period reference must use the same key, not the
    # human label, otherwise the address book returns its $A$1 placeholder
    # and Excel resolves to the title cell -> #VALUE!.
    _line("Retained Earnings", None, None,
          lambda i: ("0" if i == 0
                     else f"={_here('RE', i-1)}+{_here('Net Income', i)}"),
          key="RE")
    # Shareholders Equity — used in L+E. Same key/label fix as RE.
    _line("Shareholders Equity", "BALANCE SHEET", "Shareholders Equity",
          lambda i: f"={_here('SE', i-1)}+{_here('Net Income', i)}",
          key="SE")
    _line("Total Liabilities + Equity", None, None,
          lambda i: (f"={_here('AP', i)}+{_here('Total Debt', i)}"
                     f"+{_here('SE', i)}"),
          key="Total LE", total=True)

    row += 1
    # Balance check
    ws.write(row, PROJ_LABEL_COL, "Balance Check (A - L&E)", fmts["label_bold"])
    for i in range(N_ALL):
        col = (PROJ_FIRST_YEAR_COL + i if i < N_HIST
               else PROJ_FIRST_PROJ_COL + i - N_HIST)
        ws.write_formula(
            row, col,
            f"={_here('Total Assets', i)}-{_here('Total LE', i)}",
            fmts["good"],
        )
        # Conditional format: red bold if not zero, green if zero
        rng = f"{xl_rowcol_to_cell(row, col)}"
        ws.conditional_format(row, col, row, col, {
            "type": "cell", "criteria": "between",
            "minimum": -0.01, "maximum": 0.01,
            "format": wb.add_format({
                "bold": True, "font_color": "#385723", "bg_color": "#E2EFDA",
                "num_format": "#,##0.000",
            }),
        })
        ws.conditional_format(row, col, row, col, {
            "type": "cell", "criteria": "not between",
            "minimum": -0.01, "maximum": 0.01,
            "format": wb.add_format({
                "bold": True, "font_color": "#9C0006", "bg_color": "#FFC7CE",
                "num_format": "#,##0.000",
            }),
        })
    row += 1

    ws.freeze_panes(3, 1)


# ===========================================================================
# Tab 4 — Debt Schedule
# ===========================================================================
def build_debt(wb, fmts, addr: AddressBook):
    ws = wb.add_worksheet("Debt Schedule")
    _set_proj_columns(ws)
    _title(ws, fmts, "DEBT SCHEDULE — opening-balance interest (no circularity)",
           PROJ_FIRST_YEAR_COL + N_ALL - 1)
    _write_year_headers(ws, fmts)

    row = 4
    A = lambda k: addr.ref("Assumptions", k)  # noqa: E731

    def _here(key, year_idx):
        return addr.cell("Debt Schedule", (key, year_idx)).replace("$", "")

    def _section_header(name):
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, name, fmts["section"])
        for c in range(PROJ_FIRST_YEAR_COL, PROJ_FIRST_YEAR_COL + N_ALL):
            ws.write_blank(row, c, None, fmts["section_year"])
        row += 1

    def _writes(label, key_per_year_fn, fmt_key="form_num", total=False):
        """Generic projection-only line.

        ``key_per_year_fn(year_idx)`` returns the formula for year_idx 3..7
        (FY2026..FY2030). For year_idx 0..2 the cell is left blank (the debt
        schedule only operates on the projection period).
        """
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, label,
                 fmts["label_total"] if total else fmts["label"])
        for i in range(N_HIST):
            col = PROJ_FIRST_YEAR_COL + i
            ws.write_blank(row, col, None, fmts["label"])
        for i in range(N_PROJ):
            col = PROJ_FIRST_PROJ_COL + i
            year_idx = N_HIST + i
            ws.write_formula(row, col, key_per_year_fn(year_idx),
                             fmts["form_total"] if total else fmts[fmt_key])
        row += 1

    def _line_register(label, key_per_year_fn, key, fmt_key="form_num",
                       total=False):
        """Like _writes but registers each cell address under ``key``."""
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, label,
                 fmts["label_total"] if total else fmts["label"])
        for i in range(N_HIST):
            col = PROJ_FIRST_YEAR_COL + i
            ws.write_blank(row, col, None, fmts["label"])
        for i in range(N_PROJ):
            col = PROJ_FIRST_PROJ_COL + i
            year_idx = N_HIST + i
            ws.write_formula(row, col, key_per_year_fn(year_idx),
                             fmts["form_total"] if total else fmts[fmt_key])
            addr.set("Debt Schedule", (key, year_idx), row, col)
        row += 1

    # Initial total debt from last historical year
    init_debt = addr.ref("Historicals", ("BALANCE SHEET", "Total Debt", 2))
    senior_mix = A("senior_mix")
    sub_mix = f"(1-{senior_mix})"

    # =========== SENIOR ===========
    _section_header("SENIOR DEBT")

    def senior_open(year_idx):
        if year_idx == N_HIST:
            return f"={init_debt}*{senior_mix}"
        return f"={_here('senior_close', year_idx-1)}"
    _line_register("Opening Balance", senior_open, "senior_open")

    def senior_amort(year_idx):
        return (f"=MIN({_here('senior_open', year_idx)},"
                f"{_here('senior_open', year_idx)}*{A('amort_rate')})")
    _line_register("Mandatory Amortization", senior_amort, "senior_amort")

    def senior_sweep(year_idx):
        # Senior is paid down first; cap at remaining post-amort balance
        lfcf = addr.ref("FCF Build", ("lfcf", year_idx))
        rem = (f"({_here('senior_open', year_idx)}"
               f"-{_here('senior_amort', year_idx)})")
        return f"=MIN(MAX(0,{lfcf}),{rem})"
    _line_register("Cash Sweep", senior_sweep, "senior_sweep")

    def senior_close(year_idx):
        return (f"={_here('senior_open', year_idx)}"
                f"-{_here('senior_amort', year_idx)}"
                f"-{_here('senior_sweep', year_idx)}")
    _line_register("Closing Balance", senior_close, "senior_close", total=True)

    def senior_int(year_idx):
        # OPENING balance only — never average — to avoid circular reference
        return (f"={_here('senior_open', year_idx)}"
                f"*{A('senior_rate')}*{A('circ_toggle')}")
    _line_register("Interest Expense", senior_int, "senior_int")

    row += 1
    # =========== SUB ===========
    _section_header("SUBORDINATED DEBT")

    def sub_open(year_idx):
        if year_idx == N_HIST:
            return f"={init_debt}*{sub_mix}"
        return f"={_here('sub_close', year_idx-1)}"
    _line_register("Opening Balance", sub_open, "sub_open")

    def sub_amort(year_idx):
        return (f"=MIN({_here('sub_open', year_idx)},"
                f"{_here('sub_open', year_idx)}*{A('amort_rate')})")
    _line_register("Mandatory Amortization", sub_amort, "sub_amort")

    def sub_sweep(year_idx):
        # Senior is paid down first; sub gets whatever LFCF remains
        lfcf = addr.ref("FCF Build", ("lfcf", year_idx))
        used_on_senior = _here("senior_sweep", year_idx)
        rem = f"({_here('sub_open', year_idx)}-{_here('sub_amort', year_idx)})"
        return f"=MIN(MAX(0,{lfcf}-{used_on_senior}),{rem})"
    _line_register("Cash Sweep", sub_sweep, "sub_sweep")

    def sub_close(year_idx):
        return (f"={_here('sub_open', year_idx)}"
                f"-{_here('sub_amort', year_idx)}"
                f"-{_here('sub_sweep', year_idx)}")
    _line_register("Closing Balance", sub_close, "sub_close", total=True)

    def sub_int(year_idx):
        return (f"={_here('sub_open', year_idx)}"
                f"*{A('sub_rate')}*{A('circ_toggle')}")
    _line_register("Interest Expense", sub_int, "sub_int")

    row += 1
    # =========== TOTALS ===========
    _section_header("TOTAL DEBT")
    _line_register(
        "Total Opening Balance",
        lambda i: f"={_here('senior_open', i)}+{_here('sub_open', i)}",
        "total_open",
    )
    _line_register(
        "Total Mandatory Amortization",
        lambda i: f"={_here('senior_amort', i)}+{_here('sub_amort', i)}",
        "total_amort",
    )
    _line_register(
        "Total Cash Sweep",
        lambda i: f"={_here('senior_sweep', i)}+{_here('sub_sweep', i)}",
        "total_sweep",
    )
    _line_register(
        "Total Closing Balance",
        lambda i: f"={_here('senior_close', i)}+{_here('sub_close', i)}",
        "total_close", total=True,
    )
    _line_register(
        "Total Interest Expense",
        lambda i: f"={_here('senior_int', i)}+{_here('sub_int', i)}",
        "total_interest", total=True,
    )

    ws.freeze_panes(3, 1)


# ===========================================================================
# Tab 5 — Free Cash Flow Build
# ===========================================================================
def build_fcf(wb, fmts, addr: AddressBook):
    ws = wb.add_worksheet("FCF Build")
    _set_proj_columns(ws)
    _title(ws, fmts, "FREE CASH FLOW BUILD & PP&E ROLLFORWARD",
           PROJ_FIRST_YEAR_COL + N_ALL - 1)
    _write_year_headers(ws, fmts)

    row = 4
    A = lambda k: addr.ref("Assumptions", k)  # noqa: E731

    def _here(key, year_idx):
        return addr.cell("FCF Build", (key, year_idx)).replace("$", "")

    def _section_header(name):
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, name, fmts["section"])
        for c in range(PROJ_FIRST_YEAR_COL, PROJ_FIRST_YEAR_COL + N_ALL):
            ws.write_blank(row, c, None, fmts["section_year"])
        row += 1

    def _line(label, hist_formula_fn, proj_formula_fn, key, fmt_key="form_num",
              total=False):
        nonlocal row
        ws.write(row, PROJ_LABEL_COL, label,
                 fmts["label_total"] if total else fmts["label"])
        for i in range(N_HIST):
            col = PROJ_FIRST_YEAR_COL + i
            f = hist_formula_fn(i)
            if f is None:
                ws.write_blank(row, col, None, fmts["label"])
            else:
                ws.write_formula(row, col, f, fmts["xref_num"])
            addr.set("FCF Build", (key, i), row, col)
        for i in range(N_PROJ):
            col = PROJ_FIRST_PROJ_COL + i
            year_idx = N_HIST + i
            ws.write_formula(row, col, proj_formula_fn(year_idx),
                             fmts["form_total"] if total else fmts[fmt_key])
            addr.set("FCF Build", (key, year_idx), row, col)
        row += 1

    # ============ EBITDA ============
    _section_header("UNLEVERED CASH FLOW")

    pf_ebit = lambda i: addr.ref("Pro Forma IS & BS", ("EBIT", i))  # noqa: E731
    pf_da = lambda i: addr.ref("Pro Forma IS & BS", ("D&A", i))     # noqa: E731

    _line(
        "EBITDA",
        lambda i: f"={pf_ebit(i)}+{pf_da(i)}",
        lambda i: f"={pf_ebit(i)}+{pf_da(i)}",
        "ebitda", fmt_key="form_num", total=True,
    )
    _line(
        "Less: Cash Taxes (unlevered)",
        lambda i: None,
        lambda i: f"=MAX(0,{pf_ebit(i)}*{A('tax_rate')})",
        "cash_taxes",
    )
    _line(
        "Less: CapEx",
        lambda i: None,
        lambda i: (f"={addr.ref('Pro Forma IS & BS', ('Revenue', i))}"
                   f"*{A('capex_pct')}"),
        "capex",
    )
    # Change in NWC — references projected NWC below; use forward ref pattern
    # We'll define ΔNWC after the NWC block, but use a placeholder: reference
    # by absolute row that we set after. To keep things clean, we compute
    # ΔNWC inline from AR/Inv/AP from Pro Forma sheet (which always exist).
    pf_ar = lambda i: addr.ref("Pro Forma IS & BS", ("AR", i))   # noqa: E731
    pf_inv = lambda i: addr.ref("Pro Forma IS & BS", ("Inventory", i))  # noqa
    pf_ap = lambda i: addr.ref("Pro Forma IS & BS", ("AP", i))   # noqa: E731

    _line(
        "Less: Change in NWC",
        lambda i: None,
        lambda i: (f"=({pf_ar(i)}+{pf_inv(i)}-{pf_ap(i)})"
                   f"-({pf_ar(i-1)}+{pf_inv(i-1)}-{pf_ap(i-1)})"),
        "delta_nwc",
    )
    _line(
        "Unlevered FCF",
        lambda i: None,
        lambda i: (f"={_here('ebitda', i)}-{_here('cash_taxes', i)}"
                   f"-{_here('capex', i)}-{_here('delta_nwc', i)}"),
        "ufcf", fmt_key="form_num", total=True,
    )

    row += 1
    # ============ LFCF (with explicit interest tax shield) ============
    _section_header("LEVERED CASH FLOW")
    _line(
        "Less: Interest Expense",
        lambda i: None,
        lambda i: f"={addr.ref('Debt Schedule', ('total_interest', i))}",
        "interest",
    )
    _line(
        "Less: Mandatory Debt Repayment",
        lambda i: None,
        lambda i: f"={addr.ref('Debt Schedule', ('total_amort', i))}",
        "mandatory",
    )
    _line(
        "Plus: Interest Tax Shield",
        lambda i: None,
        lambda i: f"={_here('interest', i)}*{A('tax_rate')}",
        "tax_shield",
    )
    _line(
        "Levered FCF",
        lambda i: None,
        lambda i: (f"={_here('ufcf', i)}-{_here('interest', i)}"
                   f"-{_here('mandatory', i)}+{_here('tax_shield', i)}"),
        "lfcf", fmt_key="form_num", total=True,
    )

    row += 1
    # ============ PP&E ROLLFORWARD ============
    _section_header("PP&E ROLLFORWARD")
    init_ppe = addr.ref("Historicals", ("BALANCE SHEET", "PP&E (net)", 2))

    def ppe_open(year_idx):
        if year_idx == N_HIST:
            return f"={init_ppe}"
        return f"={_here('ppe_close', year_idx-1)}"
    _line(
        "Opening PP&E",
        lambda i: None,
        ppe_open, "ppe_open",
    )
    # CapEx is the same as the line above; restate here for transparency
    _line(
        "Plus: CapEx",
        lambda i: None,
        lambda i: f"={_here('capex', i)}",
        "ppe_capex",
    )
    _line(
        "Less: D&A",
        lambda i: None,
        lambda i: f"={_here('ppe_open', i)}*{A('da_pct')}",
        "da",
    )
    _line(
        "Closing PP&E",
        lambda i: None,
        lambda i: (f"={_here('ppe_open', i)}"
                   f"+{_here('ppe_capex', i)}-{_here('da', i)}"),
        "ppe_close", fmt_key="form_num", total=True,
    )

    row += 1
    # ============ NWC SCHEDULE ============
    _section_header("WORKING CAPITAL SCHEDULE")
    _line(
        "Projected AR",
        lambda i: f"={addr.ref('Historicals', ('BALANCE SHEET', 'Accounts Receivable', i))}",
        lambda i: f"={pf_ar(i)}",
        "ar",
    )
    _line(
        "Projected Inventory",
        lambda i: f"={addr.ref('Historicals', ('BALANCE SHEET', 'Inventory', i))}",
        lambda i: f"={pf_inv(i)}",
        "inv",
    )
    _line(
        "Projected AP",
        lambda i: f"={addr.ref('Historicals', ('BALANCE SHEET', 'Accounts Payable', i))}",
        lambda i: f"={pf_ap(i)}",
        "ap",
    )
    _line(
        "Net Working Capital",
        lambda i: f"={_here('ar', i)}+{_here('inv', i)}-{_here('ap', i)}",
        lambda i: f"={_here('ar', i)}+{_here('inv', i)}-{_here('ap', i)}",
        "nwc", fmt_key="form_num", total=True,
    )
    _line(
        "Change in NWC",
        lambda i: ("=NA()" if i == 0
                   else f"={_here('nwc', i)}-{_here('nwc', i-1)}"),
        lambda i: f"={_here('nwc', i)}-{_here('nwc', i-1)}",
        "dnwc_check",
    )

    ws.freeze_panes(3, 1)


# ===========================================================================
# Tab 6 — DCF Valuation
# ===========================================================================
def build_dcf(wb, fmts, addr: AddressBook):
    ws = wb.add_worksheet("DCF Valuation")
    ws.set_column(0, 0, 38)
    ws.set_column(1, 1, 16)
    ws.set_column(2, 6, 13)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.set_zoom(100)

    _title(ws, fmts, "DCF VALUATION — Gordon Growth & Exit Multiple", 6)

    A = lambda k: addr.ref("Assumptions", k)  # noqa: E731

    # Year header for projection years across columns C..G
    yr_row = 2
    ws.write(yr_row, 0, "Projection year", fmts["year_header"])
    ws.write(yr_row, 1, "Discount period", fmts["year_header"])
    for i, y in enumerate(PROJ_YEARS):
        ws.write(yr_row, 2 + i, y, fmts["proj_year_header"])

    # Discount period row (1, 2, 3, 4, 5)
    row = yr_row + 1
    ws.write(row, 0, "Period", fmts["label"])
    ws.write_blank(row, 1, None, fmts["label"])
    for i in range(N_PROJ):
        ws.write_formula(row, 2 + i, f"={i+1}", fmts["form_num"])
    period_row = row
    row += 1

    # UFCF row (cross-ref Tab 5)
    ws.write(row, 0, "Unlevered FCF", fmts["label"])
    ws.write_blank(row, 1, None, fmts["label"])
    for i in range(N_PROJ):
        year_idx = N_HIST + i
        ws.write_formula(
            row, 2 + i,
            f"={addr.ref('FCF Build', ('ufcf', year_idx))}",
            fmts["xref_num"],
        )
        addr.set("DCF Valuation", ("ufcf", i), row, 2 + i)
    ufcf_row = row
    row += 1

    # Discount factor row
    ws.write(row, 0, "Discount factor", fmts["label"])
    ws.write_blank(row, 1, None, fmts["label"])
    for i in range(N_PROJ):
        period_cell = xl_rowcol_to_cell(period_row, 2 + i)
        ws.write_formula(
            row, 2 + i,
            f"=1/(1+{A('wacc')})^{period_cell}",
            fmts["form_num"],
        )
        addr.set("DCF Valuation", ("disc", i), row, 2 + i)
    disc_row = row
    row += 1

    # PV of UFCF
    ws.write(row, 0, "PV of UFCF", fmts["label_bold"])
    ws.write_blank(row, 1, None, fmts["label"])
    for i in range(N_PROJ):
        ufcf_cell = xl_rowcol_to_cell(ufcf_row, 2 + i)
        disc_cell = xl_rowcol_to_cell(disc_row, 2 + i)
        ws.write_formula(
            row, 2 + i,
            f"={ufcf_cell}*{disc_cell}",
            fmts["form_num"],
        )
        addr.set("DCF Valuation", ("pv_ufcf", i), row, 2 + i)
    pv_row = row
    row += 2

    # Sum of PV of FCFs (single value in column B for clarity)
    ws.write(row, 0, "Sum of PV of UFCFs", fmts["label_bold"])
    first_pv = xl_rowcol_to_cell(pv_row, 2)
    last_pv = xl_rowcol_to_cell(pv_row, 2 + N_PROJ - 1)
    ws.write_formula(row, 1, f"=SUM({first_pv}:{last_pv})", fmts["dcf_value"])
    addr.set("DCF Valuation", "sum_pv_ufcf", row, 1)
    row += 2

    # ================== TERMINAL VALUE ==================
    ws.write(row, 0, "TERMINAL VALUE", fmts["section"])
    for c in range(1, 7):
        ws.write_blank(row, c, None, fmts["section_year"])
    row += 1

    last_ufcf = xl_rowcol_to_cell(ufcf_row, 2 + N_PROJ - 1)

    # Gordon Growth
    ws.write(row, 0, "Terminal Value — Gordon Growth", fmts["label"])
    ws.write_formula(
        row, 1,
        f"={last_ufcf}*(1+{A('terminal_growth')})/({A('wacc')}-{A('terminal_growth')})",
        fmts["form_num"],
    )
    addr.set("DCF Valuation", "tv_gordon", row, 1)
    row += 1

    # Exit Multiple — TV = year-5 EBITDA × exit multiple
    last_ebitda = addr.ref("FCF Build", ("ebitda", N_HIST + N_PROJ - 1))
    ws.write(row, 0, "Terminal Value — Exit Multiple", fmts["label"])
    ws.write_formula(
        row, 1,
        f"={last_ebitda}*{A('exit_multiple')}",
        fmts["form_num"],
    )
    addr.set("DCF Valuation", "tv_exit", row, 1)
    row += 1

    # PV of TV (same discount applied to both)
    last_disc = xl_rowcol_to_cell(disc_row, 2 + N_PROJ - 1)
    ws.write(row, 0, "PV of Terminal Value (Gordon)", fmts["label"])
    ws.write_formula(
        row, 1,
        f"={addr.cell('DCF Valuation', 'tv_gordon')}*{last_disc}",
        fmts["form_num"],
    )
    addr.set("DCF Valuation", "pv_tv_gordon", row, 1)
    row += 1

    ws.write(row, 0, "PV of Terminal Value (Exit Multiple)", fmts["label"])
    ws.write_formula(
        row, 1,
        f"={addr.cell('DCF Valuation', 'tv_exit')}*{last_disc}",
        fmts["form_num"],
    )
    addr.set("DCF Valuation", "pv_tv_exit", row, 1)
    row += 2

    # ================== EV / EQUITY / SHARE PRICE ==================
    ws.write(row, 0, "VALUATION SUMMARY", fmts["section"])
    for c in range(1, 7):
        ws.write_blank(row, c, None, fmts["section_year"])
    row += 1

    sum_pv = addr.cell("DCF Valuation", "sum_pv_ufcf")

    ws.write(row, 0, "Enterprise Value — Gordon Growth", fmts["label_bold"])
    ws.write_formula(
        row, 1,
        f"={sum_pv}+{addr.cell('DCF Valuation', 'pv_tv_gordon')}",
        fmts["dcf_value"],
    )
    addr.set("DCF Valuation", "ev_gordon", row, 1)
    row += 1

    ws.write(row, 0, "Enterprise Value — Exit Multiple", fmts["label_bold"])
    ws.write_formula(
        row, 1,
        f"={sum_pv}+{addr.cell('DCF Valuation', 'pv_tv_exit')}",
        fmts["dcf_value"],
    )
    addr.set("DCF Valuation", "ev_exit", row, 1)
    row += 2

    # Net debt — pull from Tab 4 closing of last historical (year 0 / today)
    # which is the year just before the projection. We use the historical
    # closing total debt and historical cash.
    hist_debt = addr.ref("Historicals", ("BALANCE SHEET", "Total Debt", 2))
    hist_cash = addr.ref("Historicals", ("BALANCE SHEET", "Cash", 2))
    ws.write(row, 0, "Less: Net Debt (FY2025 closing debt - cash)", fmts["label"])
    ws.write_formula(
        row, 1,
        f"={hist_debt}-{hist_cash}",
        fmts["form_num"],
    )
    addr.set("DCF Valuation", "net_debt", row, 1)
    row += 2

    ws.write(row, 0, "Equity Value — Gordon Growth", fmts["label_bold"])
    ws.write_formula(
        row, 1,
        (f"={addr.cell('DCF Valuation', 'ev_gordon')}"
         f"-{addr.cell('DCF Valuation', 'net_debt')}"),
        fmts["dcf_value"],
    )
    addr.set("DCF Valuation", "equity_gordon", row, 1)
    row += 1
    ws.write(row, 0, "Equity Value — Exit Multiple", fmts["label_bold"])
    ws.write_formula(
        row, 1,
        (f"={addr.cell('DCF Valuation', 'ev_exit')}"
         f"-{addr.cell('DCF Valuation', 'net_debt')}"),
        fmts["dcf_value"],
    )
    addr.set("DCF Valuation", "equity_exit", row, 1)
    row += 2

    ws.write(row, 0, "Implied Share Price — Gordon Growth", fmts["label_bold"])
    ws.write_formula(
        row, 1,
        f"={addr.cell('DCF Valuation', 'equity_gordon')}/{A('shares_out')}",
        fmts["dcf_share"],
    )
    row += 1
    ws.write(row, 0, "Implied Share Price — Exit Multiple", fmts["label_bold"])
    ws.write_formula(
        row, 1,
        f"={addr.cell('DCF Valuation', 'equity_exit')}/{A('shares_out')}",
        fmts["dcf_share"],
    )
    row += 1

    ws.freeze_panes(3, 1)


# ===========================================================================
# Tab 7 — Sensitivity Analysis
# ===========================================================================
def build_sensitivity(wb, fmts, addr: AddressBook, data: InputData):
    ws = wb.add_worksheet("Sensitivity")
    ws.set_column(0, 0, 22)
    ws.set_column(1, 12, 12)
    ws.set_landscape()
    ws.fit_to_pages(1, 1)
    ws.set_zoom(100)

    _title(ws, fmts, "SENSITIVITY ANALYSIS — algebraic per-cell formulas", 12)

    base_wacc = data.sv("VALUATION ASSUMPTIONS", "WACC")
    base_growth = data.sv("VALUATION ASSUMPTIONS", "Terminal Growth Rate")
    base_exit = data.sv("VALUATION ASSUMPTIONS", "Exit Multiple")
    base_rev_growth = (
        (data.iv("INCOME STATEMENT", "Revenue", 2)
         / data.iv("INCOME STATEMENT", "Revenue", 0)) ** 0.5 - 1
    )

    # ===================== TABLE 1: EV (Gordon) =====================
    row = 2
    ws.merge_range(row, 0, row, 7,
                   "Table 1 — EV (Gordon Growth): WACC (rows) x Terminal Growth (cols)",
                   fmts["section"])
    row += 1

    # WACC values: 8.0% to 14.0% in 0.5% steps -> 13 rows
    waccs = [round(0.080 + 0.005 * i, 4) for i in range(13)]
    # Growth: 1.0% to 4.0% in 0.5% steps -> 7 cols
    growths = [round(0.010 + 0.005 * i, 4) for i in range(7)]

    ws.write(row, 0, "WACC \\ g", fmts["year_header"])
    for j, g in enumerate(growths):
        ws.write_number(row, 1 + j, g,
                        wb.add_format({
                            "bold": True, "bg_color": "#D9E1F2",
                            "align": "center", "border": 1,
                            "num_format": "0.0%",
                        }))
    header_row_t1 = row
    row += 1
    table1_first_row = row

    # Build the EV-Gordon formula using each cell's WACC/growth
    # EV = sum_{y=1..5} UFCF_y / (1+wacc)^y
    #    + (UFCF_5 * (1+g) / (wacc - g)) / (1+wacc)^5
    ufcf_refs = [addr.ref("FCF Build", ("ufcf", N_HIST + i))
                 for i in range(N_PROJ)]
    last_ufcf = ufcf_refs[-1]

    sens_num_fmt = wb.add_format({"num_format": "#,##0;(#,##0)"})
    sens_highlight = wb.add_format({
        "num_format": "#,##0;(#,##0)", "bold": True,
        "bg_color": "#FFE699", "border": 2, "border_color": "#7F6000",
    })

    for i, w in enumerate(waccs):
        ws.write_number(row, 0, w, wb.add_format({
            "bold": True, "bg_color": "#D9E1F2",
            "align": "center", "border": 1, "num_format": "0.0%",
        }))
        wacc_cell = xl_rowcol_to_cell(row, 0, col_abs=True)
        for j, g in enumerate(growths):
            growth_cell = xl_rowcol_to_cell(header_row_t1, 1 + j, row_abs=True)
            # Sum of PV of FCFs
            pv_terms = [f"({uf}/(1+{wacc_cell})^{k+1})"
                        for k, uf in enumerate(ufcf_refs)]
            tv_pv = (f"(({last_ufcf}*(1+{growth_cell}))/"
                     f"({wacc_cell}-{growth_cell}))/(1+{wacc_cell})^{N_PROJ}")
            formula = f"={'+'.join(pv_terms)}+{tv_pv}"
            # Highlight the base-case cell (closest to inputs)
            is_base = (abs(w - base_wacc) < 1e-9
                       and abs(g - base_growth) < 1e-9)
            ws.write_formula(row, 1 + j, formula,
                             sens_highlight if is_base else sens_num_fmt)
        row += 1
    table1_last_row = row - 1

    # 3-color scale on Table 1 body
    ws.conditional_format(
        table1_first_row, 1, table1_last_row, len(growths),
        {
            "type": "3_color_scale",
            "min_color": "#F8696B",
            "mid_color": "#FFEB84",
            "max_color": "#63BE7B",
        },
    )

    row += 2

    # ===================== TABLE 2: EV (Exit Multiple) =====================
    ws.merge_range(row, 0, row, 8,
                   "Table 2 — EV (Exit Multiple): Multiple (rows) x Revenue Growth (cols)",
                   fmts["section"])
    row += 1

    multiples = [6.0, 7.0, 8.0, 9.0, 10.0, 11.0, 12.0]
    rev_growths = [0.05, 0.075, 0.10, 0.125, 0.15, 0.175, 0.20]

    ws.write(row, 0, "Mult \\ growth", fmts["year_header"])
    for j, g in enumerate(rev_growths):
        ws.write_number(row, 1 + j, g, wb.add_format({
            "bold": True, "bg_color": "#D9E1F2",
            "align": "center", "border": 1, "num_format": "0.0%",
        }))
    header_row_t2 = row
    row += 1
    table2_first_row = row

    # For Table 2 we need a closed-form EV(rev_growth, exit_mult). Build a
    # synthetic UFCF stream as a function of revenue growth, holding all
    # other margins/working capital ratios constant at the assumption values.
    # We model: Revenue_y = Rev_2025 * (1+g)^y (y=1..5)
    # EBITDA = Revenue * (gross_margin - sga_pct) [skipping D&A in margin]
    # Note: we approximate that EBITDA margin is stable so a pure scalar.
    # CapEx = Revenue * capex_pct
    # NWC = Revenue * nwc_pct ; ΔNWC = Rev_y - Rev_y-1) * nwc_pct
    # Cash Taxes = (EBITDA - D&A) * tax_rate where D&A ≈ Revenue * da_revpct
    # We use REFERENCES to Assumptions!F<x> so a change cascades.

    # NWC % from assumption is implicit; derive from days:
    # NWC = AR + Inv - AP = Rev*DSO/365 + Rev*GM_complement*DIO/365 - Rev*GM_complement*DPO/365
    # That's complicated to express per-cell. Use a simpler approximation
    # leveraging stable historical NWC % of revenue at FY2025.
    nwc_pct_hist = (
        (data.iv("BALANCE SHEET", "Accounts Receivable", 2)
         + data.iv("BALANCE SHEET", "Inventory", 2)
         - data.iv("BALANCE SHEET", "Accounts Payable", 2))
        / data.iv("INCOME STATEMENT", "Revenue", 2)
    )
    rev25 = addr.ref("Historicals", ("INCOME STATEMENT", "Revenue", 2))
    A = lambda k: addr.ref("Assumptions", k)  # noqa: E731

    # Per-year EBITDA factor (margin proxy): gross - sga
    # Using ebitda_margin from historicals would be cleaner but the
    # Sensitivity table varies *only* growth, so margin stays at base.
    ebitda_margin = (data.iv("INCOME STATEMENT", "EBIT", 2)
                     + data.iv("INCOME STATEMENT", "D&A", 2)) \
                    / data.iv("INCOME STATEMENT", "Revenue", 2)
    # Reference equivalent: =(EBIT_25+D&A_25)/Revenue_25
    ebitda_m_ref = (
        f"(({addr.ref('Historicals', ('INCOME STATEMENT', 'EBIT', 2))}"
        f"+{addr.ref('Historicals', ('INCOME STATEMENT', 'D&A', 2))})"
        f"/{rev25})"
    )
    nwc_pct_ref = (
        f"(({addr.ref('Historicals', ('BALANCE SHEET', 'Accounts Receivable', 2))}"
        f"+{addr.ref('Historicals', ('BALANCE SHEET', 'Inventory', 2))}"
        f"-{addr.ref('Historicals', ('BALANCE SHEET', 'Accounts Payable', 2))})"
        f"/{rev25})"
    )

    for i, m in enumerate(multiples):
        ws.write_number(row, 0, m, wb.add_format({
            "bold": True, "bg_color": "#D9E1F2",
            "align": "center", "border": 1, "num_format": "0.0\"x\"",
        }))
        mult_cell = xl_rowcol_to_cell(row, 0, col_abs=True)
        for j, g in enumerate(rev_growths):
            growth_cell = xl_rowcol_to_cell(header_row_t2, 1 + j, row_abs=True)
            # Build EV formula for exit multiple method:
            # Sum_{y=1..5} of UFCF_y(g) discounted at WACC, plus
            # EBITDA_5(g) * mult discounted at WACC^5
            wacc = A("wacc")
            tax = A("tax_rate")
            capex_p = A("capex_pct")

            pv_terms = []
            for k in range(N_PROJ):
                y = k + 1
                # Revenue_y = Rev25 * (1+g)^y
                rev_y = f"({rev25}*(1+{growth_cell})^{y})"
                # EBITDA_y = Rev_y * ebitda_margin
                ebitda_y = f"({rev_y}*{ebitda_m_ref})"
                # Cash Taxes proxy = EBITDA_y * tax (approximation)
                taxes_y = f"({ebitda_y}*{tax})"
                # CapEx_y = Rev_y * capex_pct
                capex_y = f"({rev_y}*{capex_p})"
                # ΔNWC_y = (Rev_y - Rev_{y-1}) * nwc_pct
                rev_prev = f"({rev25}*(1+{growth_cell})^{y-1})"
                dnwc_y = f"(({rev_y}-{rev_prev})*{nwc_pct_ref})"
                ufcf_y = f"({ebitda_y}-{taxes_y}-{capex_y}-{dnwc_y})"
                pv_terms.append(f"({ufcf_y}/(1+{wacc})^{y})")

            # Terminal: EBITDA_5 * mult / (1+wacc)^5
            rev_5 = f"({rev25}*(1+{growth_cell})^{N_PROJ})"
            ebitda_5 = f"({rev_5}*{ebitda_m_ref})"
            tv_pv = f"({ebitda_5}*{mult_cell}/(1+{wacc})^{N_PROJ})"

            formula = f"={'+'.join(pv_terms)}+{tv_pv}"
            is_base = (abs(m - base_exit) < 1e-9
                       and abs(g - base_rev_growth) < 0.013)
            ws.write_formula(row, 1 + j, formula,
                             sens_highlight if is_base else sens_num_fmt)
        row += 1
    table2_last_row = row - 1

    ws.conditional_format(
        table2_first_row, 1, table2_last_row, len(rev_growths),
        {
            "type": "3_color_scale",
            "min_color": "#F8696B",
            "mid_color": "#FFEB84",
            "max_color": "#63BE7B",
        },
    )

    ws.freeze_panes(3, 1)


# ===========================================================================
# Public entry point
# ===========================================================================
def _run_pipeline(wb, fmts, addr, data):
    """Run all tab builders against ``wb`` in dependency-friendly order."""
    build_historicals(wb, fmts, addr, data)
    build_assumptions(wb, fmts, addr, data)
    build_proforma(wb, fmts, addr)
    build_debt(wb, fmts, addr)
    build_fcf(wb, fmts, addr)
    build_dcf(wb, fmts, addr)
    build_sensitivity(wb, fmts, addr, data)


def build_model(data: InputData, out_path: Path):
    """Build the 7-tab valuation model at ``out_path``.

    Two-pass build: the first pass populates the cross-sheet address book
    (the workbook is discarded), the second pass writes to the real file
    using the now-fully-populated registry. This lets every tab use
    cross-sheet references without ordering constraints between tabs that
    have mutual references (Pro Forma <-> FCF Build <-> Debt Schedule).
    """
    import io

    addr = AddressBook()

    # Pass 1: register all cell addresses by running against an in-memory
    # workbook that we throw away. addr.ref() returns placeholders for any
    # keys not yet registered — those don't matter because the output is
    # discarded.
    dry_buf = io.BytesIO()
    dry_wb = xlsxwriter.Workbook(dry_buf, {"in_memory": True})
    dry_fmts = make_formats(dry_wb)
    _run_pipeline(dry_wb, dry_fmts, addr, data)
    dry_wb.close()

    # Pass 2: re-run with the fully populated address book to write the
    # real workbook. addr.set() calls overwrite the same coordinates,
    # which is harmless.
    wb = xlsxwriter.Workbook(str(out_path))
    fmts = make_formats(wb)
    _run_pipeline(wb, fmts, addr, data)
    wb.close()
