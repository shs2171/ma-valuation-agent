# CLAUDE.md — Project context for Claude Code

## Purpose
PE/M&A DCF valuation agent. Analyst uploads a target company's historical
financials in a structured Excel template; the agent emits a 7-tab
projection + valuation model where every cell except the historical
inputs is a traceable Excel formula.

## Hard constraints (do not relax without discussion)
- Output is generated with **xlsxwriter only**. The reader uses openpyxl
  because xlsxwriter is write-only.
- The **only** hardcoded values in the output workbook are the historical
  numbers from the input file, written into the `Historicals` tab. Every
  other cell across all 7 tabs is a formula (`write_formula`). Sensitivity
  axis labels (WACC values, growth %, multiples) are the one tolerated
  exception — they are inputs to algebraic per-cell formulas.
- Interest expense uses **opening debt balance only** (never average) so
  the model is non-circular. The `Circularity Breaker` toggle on the
  Assumptions tab multiplies all interest; setting it to 0 zeroes out
  interest for troubleshooting.
- The Cash Sweep references LFCF; LFCF does not reference Sweep — the
  dependency graph is acyclic.
- Levered FCF includes an explicit Interest Tax Shield line. Without it,
  the projected balance sheet would be off by `Interest x tax_rate` each
  year because the Cash Taxes line in the FCF build uses unlevered EBIT
  (correct for the DCF, wrong for the cash flow). With it, the BS ties
  to zero.
- The PP&E rollforward (Tab 5) is the source of truth for D&A. The IS
  D&A line on Tab 3 cross-references the PP&E rollforward, so D&A grows
  with CapEx.

## Architecture

```
agent.py        — CLI entry: --template / --sample / --input
schema.py       — Shared row labels, year lists, and layout function
template.py     — Generates the blank input template + sample-data file
reader.py       — Reads + validates the analyst input; prints a quality summary
model.py        — Builds the 7-tab output workbook
simulate.py     — Pure-Python numeric simulator that mirrors model.py
                  (used to verify BS balance and DCF math without Excel)
verify.py       — Structural checks on the generated .xlsx
```

`model.py` is the largest file. Key components:
- **`AddressBook`** — registry mapping `(sheet, key)` to absolute cell
  addresses. Returns harmless placeholders for unregistered keys, which
  enables the two-pass build below.
- **Two-pass build** — the address book is populated by running the full
  pipeline once against an in-memory throwaway workbook, then the real
  workbook is generated with the registry fully populated. This resolves
  the mutual references between Pro Forma <-> FCF Build <-> Debt Schedule.
- **`make_formats`** — single source for all cell formats (blue =
  hardcoded historical, black = same-sheet formula, green = cross-sheet
  reference, yellow background = editable assumption).
- **Per-tab builders** — `build_historicals`, `build_assumptions`,
  `build_proforma`, `build_debt`, `build_fcf`, `build_dcf`,
  `build_sensitivity`. All called by `_run_pipeline`.

## Tab layout

| Tab                | Cols                          | Notes |
|--------------------|-------------------------------|-------|
| Historicals        | A=label, B-D=FY2023-25        | Hardcoded data + calculated ratio formulas. |
| Assumptions        | A=label, B-D=hist refs, E=avg, F=value, G=trend | F column is the "single source of truth" for projections. |
| Pro Forma IS & BS  | A=label, B-D=hist (xref), E-I=FY2026-30E projections | BS plug = Cash. Has a Balance Check row. |
| Debt Schedule      | A=label, E-I=projections      | Senior + sub tranches; sweep in MIN() form. |
| FCF Build          | A=label, E-I=projections      | EBITDA, taxes, capex, PP&E rollforward, NWC, UFCF, LFCF. |
| DCF Valuation      | A=label, B=value, C-G=year cols | Both Gordon and Exit Multiple methods. |
| Sensitivity        | 2D grids                      | Algebraic per-cell formulas, no Data Tables. |

## Color coding (must stay consistent)
- Blue text  (`#1F4E79`) — hardcoded historical input
- Black text — formula inside the same tab
- Green text (`#385723`) — cross-sheet reference
- Yellow bg  (`#FFF2CC`) — editable assumption

## Adding a new assumption
1. Add the row in `build_assumptions` via `_assum_row` (driver) or
   `_scalar_assum` (single value). Pass a unique `key`.
2. Reference it from any tab via `addr.ref("Assumptions", key)`.
3. If the new assumption derives from history, add a corresponding row
   on the Historicals tab in `build_historicals` registered under the
   same `key`.

## Testing
- `python3 agent.py --sample` exercises the full pipeline end-to-end.
- `python3 simulate.py` runs a Python implementation of the same logic
  and prints a balance-sheet check + DCF summary. Use this whenever you
  change a formula to confirm the model still ties.
- `python3 verify.py` walks the .xlsx and confirms there are no
  hardcoded numbers outside Historicals (and the Sensitivity axis
  labels).

## Things to know before editing
- `addr.set` and `addr.ref` are the only API for cross-sheet references.
  Never hand-encode a coordinate like `'Sheet'!$A$1` outside the
  AddressBook.
- The dry-run pass means a builder can reference any other tab's keys
  without ordering constraints — but new keys must be registered in
  `addr.set` calls during the same builder, or the second pass will
  emit placeholder `$A$1` references.
- Excel doesn't have a "today" — projection year `i` indices are
  0-based: 0..2 are historical (FY2023-25), 3..7 are projection
  (FY2026-30E). All cross-tab keys use this index convention.
