# PE/M&A DCF Valuation Agent

A Python agent that converts a target company's historical financials
into a fully-formula-driven 5-year projection model with debt schedule
and DCF valuation. Generated with `xlsxwriter`. Every cell except the
historical inputs is a traceable Excel formula — analysts can click any
projection or valuation cell and trace the dependency chain back to
either the Historicals tab or the Assumptions tab.

## Quick start

```bash
# 1) Generate the blank input template
python3 agent.py --template

# 2) Open input_template.xlsx, fill in the yellow cells with the target's
#    historical financials, save.

# 3) Build the model
python3 agent.py --input input_template.xlsx
#    -> writes valuation_model.xlsx

# Optional: run end-to-end with built-in mid-market sample data
python3 agent.py --sample
python3 agent.py --sample --output demo.xlsx
```

## CLI

```
python3 agent.py --template
python3 agent.py --sample [--output FILE]
python3 agent.py --input FILE [--output FILE]
```

## Output workbook — 7 tabs

| # | Tab                | Purpose |
|---|--------------------|---------|
| 1 | Historicals        | Hardcoded inputs (blue text) plus calculated ratio formulas (gross margin, EBITDA margin, SG&A %, revenue YoY, CapEx %, DSO/DIO/DPO, cash conversion cycle). |
| 2 | Assumptions        | Every projection driver in one place. Each row shows historicals (B-D), the auto-derived 3-yr average / CAGR (E), the editable assumption (F, yellow), and a trend note (G). |
| 3 | Pro Forma IS & BS  | 5-year IS + BS. Cash is the BS plug. Includes a Balance Check row with conditional formatting (green = ties, red = doesn't). |
| 4 | Debt Schedule      | Senior + subordinated tranches. Interest computed on **opening** balance only (no circular reference). Mandatory amortization plus cash sweep using `MIN(MAX(0, LFCF), remaining)` to prevent negative debt. |
| 5 | FCF Build          | EBITDA → unlevered FCF → levered FCF, plus a PP&E rollforward (Opening + CapEx − D&A = Closing) and a working capital schedule (AR/Inv/AP/NWC/ΔNWC). |
| 6 | DCF Valuation      | PV of UFCFs at WACC, plus terminal value computed both ways (Gordon Growth and Exit Multiple). EV → Equity Value → Implied Share Price for each method. |
| 7 | Sensitivity        | Two algebraic sensitivity grids (no Excel Data Tables). EV(Gordon) at WACC × Terminal Growth, and EV(Exit) at Exit Multiple × Revenue Growth. 3-color scale + base-case highlight. |

## Architecture

```
agent.py        CLI dispatcher
schema.py       Shared row labels, year lists, layout helper
template.py     Generates input_template.xlsx; --sample fills it with realistic data
reader.py       Reads and validates an analyst-filled template (openpyxl)
model.py        Two-pass workbook builder (xlsxwriter)
simulate.py     Pure-Python simulator that mirrors the Excel formula chain
verify.py       Structural checks on the generated .xlsx
```

The builder uses an `AddressBook` registry so every cross-sheet
reference (`'FCF Build'!$E$10`) is resolved through a `(sheet, key)`
lookup rather than hand-encoded coordinates. To support mutual
references between tabs (Pro Forma <-> FCF Build <-> Debt Schedule), the
pipeline runs twice: once against an in-memory throwaway workbook to
populate the address registry, then against the real output file.

## Color coding

| Color                 | Meaning |
|-----------------------|---------|
| Blue text  `#1F4E79`  | Hardcoded historical input |
| Black text            | Formula referencing same tab |
| Green text `#385723`  | Cross-sheet reference |
| Yellow background     | Editable assumption |

## Number formatting

| Type        | Format                |
|-------------|-----------------------|
| Currency    | `#,##0.0;(#,##0.0)`   |
| Percentages | `0.0%`                |
| Multiples   | `0.0x` / `0.00x`      |
| Days        | `0.0`                 |
| Years       | Text (`FY2026E`) — never numeric, prevents `2,025` formatting |

## Formula audit guide

To trace any projection or valuation back to its inputs:

1. **Click the cell** on any projection tab. Excel highlights its
   precedents.
2. Cell will reference one of:
   - A green cross-sheet address into `Historicals!` — the input data.
   - A green cross-sheet address into `Assumptions!$F$x` — an editable
     driver. Click that cell on the Assumptions tab to see how it was
     derived (3-yr average / CAGR formula in column E).
   - A black same-sheet address — usually a peer line on the same tab
     (e.g. EBIT references Gross Profit and SG&A from earlier rows).
3. **Walking the chain** for a typical projection cell:
   - `Pro Forma!E6` (FY2026E Revenue) `= D6 * (1+Assumptions!$F$6)`
   - `D6` is `=Historicals!$D$6` (FY2025 actual revenue, blue)
   - `Assumptions!$F$6` defaults to `=E6` (the 3-yr CAGR formula in E),
     but is editable.

### Specific dependency chains
- **Cash** on Pro Forma BS: `Cash_y = Cash_{y-1} + LFCF_y - Sweep_y`.
  LFCF lives on FCF Build, Sweep on Debt Schedule. Both are pulled by
  cross-sheet ref.
- **Interest Expense** on Pro Forma IS: `='Debt Schedule'!total_interest`.
  On the Debt Schedule, interest = `Opening * Rate * Circ_Toggle`. The
  Opening is the prior period's Closing, which depends on prior
  Mandatory + Sweep — but Sweep depends on LFCF, **not** on this period's
  Interest. So no circular reference.
- **D&A** on Pro Forma IS: `='FCF Build'!da`. On FCF Build, `da = Opening_PPE * da_pct`. PP&E rolls forward dynamically, so D&A grows with CapEx.

## Verification

```bash
# Regenerate the model from sample data
python3 agent.py --sample

# Numeric simulation that mirrors the Excel formula chain
python3 simulate.py
# -> projection table + balance-check table + DCF summary

# Structural check on the generated workbook
python3 verify.py
# -> confirms no hardcoded numbers outside Historicals tab
```

The simulator and the workbook share the same input file, so any change
in `template.SAMPLE_DATA` flows through both sides.

## What's not modeled (yet)
- Dividends or share buybacks (SE = prior + Net Income only)
- Stock-based comp (no add-back)
- Multiple debt currencies / floating rates
- Working capital seasonality (annual averages only)
- Acquisitions, divestitures, restructuring charges

## License
Internal tool. No license declared.
