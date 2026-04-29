# DATA_GUIDE.md — Input field reference

This is the spec for `input_template.xlsx`. Every field is read by
`reader.py` and validated. Generate the blank template with
`python3 agent.py --template`.

All currency fields are in **$mm** (millions of dollars). All
percentage fields are **decimal** (e.g. `0.25` for 25%, not `25`).

The template has six labeled sections. The four "per-year" sections
take three values each (FY2023, FY2024, FY2025). The two "scalar"
sections take a single value in column B.

---

## Section 1 — INCOME STATEMENT (per-year)

| Row                | Format    | Required cross-checks                |
|--------------------|-----------|--------------------------------------|
| Revenue            | $mm > 0   | —                                    |
| COGS               | $mm > 0   | —                                    |
| Gross Profit       | $mm       | Must equal `Revenue - COGS` (±0.5%)  |
| SG&A               | $mm > 0   | —                                    |
| D&A                | $mm > 0   | —                                    |
| EBIT               | $mm       | Must equal `Gross Profit - SG&A - D&A` (±0.5%) |
| Interest Expense   | $mm >= 0  | Net interest paid                    |
| EBT                | $mm       | Earnings before tax                  |
| Taxes              | $mm >= 0  | Income tax expense                   |
| Net Income         | $mm       | Net income to common                 |

Example (FY2025): Revenue 580.0, COGS 273.0, GP 307.0, SG&A 159.0,
D&A 24.0, EBIT 124.0, Interest 10.4, EBT 113.6, Taxes 28.4, NI 85.2.

---

## Section 2 — BALANCE SHEET (per-year, end-of-period)

| Row                  | Format   | Notes                                |
|----------------------|----------|--------------------------------------|
| Cash                 | $mm >= 0 | Cash & equivalents                   |
| Accounts Receivable  | $mm >= 0 | Trade A/R                            |
| Inventory            | $mm >= 0 | Inventory                            |
| PP&E (net)           | $mm >= 0 | Net of accumulated depreciation      |
| Total Assets         | $mm > 0  | Sum of all assets                    |
| Accounts Payable     | $mm >= 0 | Trade A/P                            |
| Total Debt           | $mm >= 0 | Senior + sub combined                |
| Shareholders Equity  | $mm      | Book equity                          |

Example (FY2025): Cash 44, AR 72, Inv 60, PP&E 142, TA 318, AP 38,
Debt 130, SE 150.

---

## Section 3 — CASH FLOW STATEMENT (per-year)

| Row                       | Format | Notes                            |
|---------------------------|--------|----------------------------------|
| Net Income                | $mm    | Should match IS Net Income       |
| D&A                       | $mm    | Should match IS D&A              |
| Change in Working Capital | $mm    | Negative = cash use              |
| CapEx                     | $mm > 0| Positive value (we subtract)     |
| Free Cash Flow            | $mm    | Reported unlevered FCF           |

Example (FY2025): NI 85.2, D&A 24.0, ΔWC -11.0, CapEx 42.0, FCF 56.2.

---

## Section 4 — WORKING CAPITAL DRIVERS (per-year)

| Row                                    | Format       | Range  |
|----------------------------------------|--------------|--------|
| DSO (Days Sales Outstanding)           | days         | 1-365  |
| DIO (Days Inventory Outstanding)       | days         | 1-365  |
| DPO (Days Payable Outstanding)         | days         | 1-365  |
| Net Working Capital                    | $mm          | —      |
| NWC as % of Revenue                    | decimal pct  | 0-1    |

These drive the projected balance sheet:
- `Projected AR_y = Revenue_y x DSO / 365`
- `Projected Inv_y = COGS_y x DIO / 365`
- `Projected AP_y = COGS_y x DPO / 365`

If your DSO/DIO/DPO are computed differently (e.g. against gross
revenue including taxes), the projected BS will drift from your
historicals. Align your day calculation to net revenue and net COGS.

Example (FY2025): DSO 45.3, DIO 80.2, DPO 50.8, NWC 94.0, NWC% 16.2%.

---

## Section 5 — DEBT ASSUMPTIONS (single value in column B)

| Field                       | Format       | Example | Notes                       |
|-----------------------------|--------------|---------|-----------------------------|
| Senior Debt Rate            | decimal pct  | 0.065   | 6.5% annual rate            |
| Sub Debt Rate               | decimal pct  | 0.105   | 10.5% annual rate           |
| Target Debt/Equity          | ratio        | 0.85    | Reference only              |
| Mandatory Amortization %    | decimal pct  | 0.05    | 5% of opening debt per year |

**Senior/sub split** is set on the Assumptions tab (default 70%
senior). To change the initial split, edit the `Senior Debt Mix %`
yellow cell on the generated `Assumptions` tab (it isn't in the input
template).

---

## Section 6 — VALUATION ASSUMPTIONS (single value in column B)

| Field                | Format       | Example | Notes                                  |
|----------------------|--------------|---------|----------------------------------------|
| WACC                 | decimal pct  | 0.105   | Discount rate for unlevered cash flows |
| Terminal Growth Rate | decimal pct  | 0.025   | Perpetuity growth in Gordon Growth     |
| Exit Multiple        | x            | 8.5     | EV / EBITDA exit                       |
| Tax Rate             | decimal pct  | 0.25    | Effective corporate rate               |
| Shares Outstanding   | mm           | 25.0    | Diluted, in millions                   |

WACC must exceed Terminal Growth or the Gordon Growth formula returns
a divide-by-zero / negative.

---

## Validation rules enforced by `reader.py`

1. **Required rows** — every label expected by the schema must exist
   in the file at the schema-defined row position, with exactly the
   matching label text.
2. **No blanks** — every input cell must be populated.
3. **Numeric** — booleans and strings rejected; everything coerces to
   float (so `45` and `45.0` both work).
4. **Percentages bounded** — every field marked `pct` must be between
   0 and 1.
5. **DSO/DIO/DPO bounds** — must be between 1 and 365.
6. **Revenue positive** — strictly > 0.
7. **Income statement ratios** — Gross Profit ≈ Revenue - COGS and
   EBIT ≈ Gross Profit - SG&A - D&A within ±0.5% of revenue.

If any validation fails, `agent.py` exits with a non-zero status and
prints every failed check.

---

## Example: filling the template

```bash
python3 agent.py --template          # writes input_template.xlsx
# open in Excel, fill the yellow cells, save
python3 agent.py --input input_template.xlsx --output deal.xlsx
```

For a working example end-to-end, run:

```bash
python3 agent.py --sample
```

This writes `sample_input.xlsx` (with realistic mid-market figures —
$580M revenue, ~15% growth, 53% gross margin, $130M debt) and then
`valuation_model.xlsx` so you can see what a fully populated model
looks like.
