"""Pure-Python numeric simulation of the model's formula chain.

Used to verify the Excel formulas produce sane outputs (balanced BS,
non-circular debt, correct DCF), since LibreOffice/Excel isn't available
to recalc the .xlsx in this environment.
"""
from dataclasses import dataclass
from pathlib import Path

from reader import read_and_validate
from schema import PROJ_YEARS, YEARS


@dataclass
class Yearly:
    revenue: float = 0.0
    cogs: float = 0.0
    gross_profit: float = 0.0
    sga: float = 0.0
    da: float = 0.0
    ebit: float = 0.0
    interest: float = 0.0
    ebt: float = 0.0
    taxes: float = 0.0
    net_income: float = 0.0
    cash: float = 0.0
    ar: float = 0.0
    inv: float = 0.0
    ap: float = 0.0
    ppe: float = 0.0
    debt: float = 0.0
    se: float = 0.0
    re: float = 0.0       # Retained Earnings — cumulative NI from t=0
    nwc: float = 0.0
    dnwc: float = 0.0
    capex: float = 0.0
    cash_taxes: float = 0.0
    ufcf: float = 0.0
    lfcf: float = 0.0
    interest_tax_shield: float = 0.0
    mandatory: float = 0.0
    sweep: float = 0.0
    senior_open: float = 0.0
    sub_open: float = 0.0
    senior_close: float = 0.0
    sub_close: float = 0.0


def simulate(input_xlsx):
    data = read_and_validate(input_xlsx)

    # ---- Assumptions (mirror Tab 2 derivations) ----
    rev = data.per_year["INCOME STATEMENT"]["Revenue"]
    growth = (rev[2] / rev[0]) ** 0.5 - 1
    gm = sum((rev[i] - data.iv("INCOME STATEMENT", "COGS", i)) / rev[i]
             for i in range(3)) / 3
    sga_pct = sum(data.iv("INCOME STATEMENT", "SG&A", i) / rev[i]
                  for i in range(3)) / 3
    capex_pct = sum(data.iv("CASH FLOW STATEMENT", "CapEx", i) / rev[i]
                    for i in range(3)) / 3
    da_pct = (
        data.iv("INCOME STATEMENT", "D&A", 1)
        / data.iv("BALANCE SHEET", "PP&E (net)", 0)
        + data.iv("INCOME STATEMENT", "D&A", 2)
        / data.iv("BALANCE SHEET", "PP&E (net)", 1)
    ) / 2
    dso = sum(data.iv("WORKING CAPITAL DRIVERS",
                      "DSO (Days Sales Outstanding)", i) for i in range(3)) / 3
    dio = sum(data.iv("WORKING CAPITAL DRIVERS",
                      "DIO (Days Inventory Outstanding)", i) for i in range(3)) / 3
    dpo = sum(data.iv("WORKING CAPITAL DRIVERS",
                      "DPO (Days Payable Outstanding)", i) for i in range(3)) / 3
    tax_rate = data.sv("VALUATION ASSUMPTIONS", "Tax Rate")
    senior_rate = data.sv("DEBT ASSUMPTIONS", "Senior Debt Rate")
    sub_rate = data.sv("DEBT ASSUMPTIONS", "Sub Debt Rate")
    amort_rate = data.sv("DEBT ASSUMPTIONS", "Mandatory Amortization %")
    senior_mix = 0.70
    wacc = data.sv("VALUATION ASSUMPTIONS", "WACC")
    g_term = data.sv("VALUATION ASSUMPTIONS", "Terminal Growth Rate")
    exit_m = data.sv("VALUATION ASSUMPTIONS", "Exit Multiple")
    shares = data.sv("VALUATION ASSUMPTIONS", "Shares Outstanding")

    n_hist = len(YEARS)
    n_proj = len(PROJ_YEARS)
    years = []

    # Seed historicals (last historical year only — needed for opening values)
    seed = Yearly(
        revenue=rev[2],
        cash=data.iv("BALANCE SHEET", "Cash", 2),
        ar=data.iv("BALANCE SHEET", "Accounts Receivable", 2),
        inv=data.iv("BALANCE SHEET", "Inventory", 2),
        ap=data.iv("BALANCE SHEET", "Accounts Payable", 2),
        ppe=data.iv("BALANCE SHEET", "PP&E (net)", 2),
        debt=data.iv("BALANCE SHEET", "Total Debt", 2),
        se=data.iv("BALANCE SHEET", "Shareholders Equity", 2),
        nwc=(data.iv("BALANCE SHEET", "Accounts Receivable", 2)
             + data.iv("BALANCE SHEET", "Inventory", 2)
             - data.iv("BALANCE SHEET", "Accounts Payable", 2)),
    )
    prev = seed
    senior_prev = seed.debt * senior_mix
    sub_prev = seed.debt * (1 - senior_mix)

    for k in range(n_proj):
        y = Yearly()
        y.revenue = prev.revenue * (1 + growth)
        y.cogs = y.revenue * (1 - gm)
        y.gross_profit = y.revenue - y.cogs
        y.sga = y.revenue * sga_pct
        # PP&E rollforward
        y.capex = y.revenue * capex_pct
        ppe_open = prev.ppe
        y.da = ppe_open * da_pct
        y.ppe = ppe_open + y.capex - y.da
        y.ebit = y.gross_profit - y.sga - y.da

        # Debt schedule: opening-only interest
        y.senior_open = senior_prev
        y.sub_open = sub_prev
        senior_amort = min(y.senior_open, y.senior_open * amort_rate)
        sub_amort = min(y.sub_open, y.sub_open * amort_rate)
        senior_int = y.senior_open * senior_rate
        sub_int = y.sub_open * sub_rate
        y.interest = senior_int + sub_int
        y.mandatory = senior_amort + sub_amort

        # Working capital
        y.ar = y.revenue * dso / 365
        y.inv = y.cogs * dio / 365
        y.ap = y.cogs * dpo / 365
        y.nwc = y.ar + y.inv - y.ap
        y.dnwc = y.nwc - prev.nwc

        # IS continuation
        y.ebt = y.ebit - y.interest
        y.taxes = max(0.0, y.ebt * tax_rate)
        y.net_income = y.ebt - y.taxes

        # FCF
        y.cash_taxes = max(0.0, y.ebit * tax_rate)
        y.ufcf = (y.ebit + y.da) - y.cash_taxes - y.capex - y.dnwc
        y.interest_tax_shield = y.interest * tax_rate
        y.lfcf = y.ufcf - y.interest - y.mandatory + y.interest_tax_shield

        # Cash sweep — senior first, then sub
        senior_sweep = min(max(0.0, y.lfcf),
                           y.senior_open - senior_amort)
        sub_sweep = min(max(0.0, y.lfcf - senior_sweep),
                        y.sub_open - sub_amort)
        y.sweep = senior_sweep + sub_sweep
        y.senior_close = y.senior_open - senior_amort - senior_sweep
        y.sub_close = y.sub_open - sub_amort - sub_sweep
        y.debt = y.senior_close + y.sub_close

        # BS plugs — must mirror the Excel formulas exactly:
        #   Cash_y = Cash_{y-1} + LFCF_y - Sweep_y
        #   SE_y   = SE_{y-1}   + NI_y
        #   RE_y   = RE_{y-1}   + NI_y   (info row, not used in L+E)
        y.cash = prev.cash + y.lfcf - y.sweep
        y.se = prev.se + y.net_income
        y.re = prev.re + y.net_income

        years.append(y)
        prev = y
        senior_prev = y.senior_close
        sub_prev = y.sub_close

    # ----- Print results -----
    print("=" * 80)
    print(f"{'Year':>8} | {'Rev':>8} {'EBITDA':>8} {'EBIT':>8} "
          f"{'Int':>6} {'NI':>7} | {'UFCF':>7} {'LFCF':>7} | "
          f"{'Cash':>7} {'Debt':>7}")
    print("-" * 80)
    for k, y in enumerate(years):
        ebitda = y.ebit + y.da
        print(f"{PROJ_YEARS[k]:>8} | {y.revenue:>8.1f} {ebitda:>8.1f} "
              f"{y.ebit:>8.1f} {y.interest:>6.2f} {y.net_income:>7.1f} | "
              f"{y.ufcf:>7.1f} {y.lfcf:>7.1f} | {y.cash:>7.1f} {y.debt:>7.1f}")
    print("=" * 80)

    # Balance check
    print("\nBalance check (Total Assets - Total L+E):")
    bad = 0
    for k, y in enumerate(years):
        total_assets = y.cash + y.ar + y.inv + y.ppe
        total_le = y.ap + y.debt + y.se
        diff = total_assets - total_le
        marker = "OK" if abs(diff) < 0.05 else "FAIL"
        if abs(diff) >= 0.05:
            bad += 1
        print(f"  {PROJ_YEARS[k]}: assets {total_assets:>8.2f} "
              f"vs L+E {total_le:>8.2f}  diff {diff:>+10.6f}  {marker}")
    print()

    # DCF
    pv_ufcf = sum(y.ufcf / (1 + wacc) ** (k + 1) for k, y in enumerate(years))
    last_ufcf = years[-1].ufcf
    last_ebitda = years[-1].ebit + years[-1].da
    tv_gordon = last_ufcf * (1 + g_term) / (wacc - g_term)
    tv_exit = last_ebitda * exit_m
    pv_tv_g = tv_gordon / (1 + wacc) ** n_proj
    pv_tv_e = tv_exit / (1 + wacc) ** n_proj
    ev_g = pv_ufcf + pv_tv_g
    ev_e = pv_ufcf + pv_tv_e
    net_debt = seed.debt - seed.cash
    eq_g = ev_g - net_debt
    eq_e = ev_e - net_debt
    sp_g = eq_g / shares
    sp_e = eq_e / shares

    print("DCF outputs:")
    print(f"  Sum PV of UFCFs            : {pv_ufcf:>12,.2f}")
    print(f"  TV (Gordon)                : {tv_gordon:>12,.2f}  "
          f"PV: {pv_tv_g:>12,.2f}")
    print(f"  TV (Exit Mult)             : {tv_exit:>12,.2f}  "
          f"PV: {pv_tv_e:>12,.2f}")
    print(f"  EV (Gordon)                : {ev_g:>12,.2f}")
    print(f"  EV (Exit Multiple)         : {ev_e:>12,.2f}")
    print(f"  Net Debt                   : {net_debt:>12,.2f}")
    print(f"  Equity Value (Gordon)      : {eq_g:>12,.2f}")
    print(f"  Equity Value (Exit)        : {eq_e:>12,.2f}")
    print(f"  Implied Share Price (G)    : ${sp_g:>11,.2f}")
    print(f"  Implied Share Price (E)    : ${sp_e:>11,.2f}")

    return bad == 0


def check_excel_formulas_match():
    """Spot-check that the generated valuation_model.xlsx Pro Forma BS
    formulas for Retained Earnings (row 25) and Shareholders Equity
    (row 26) implement ``prior + Net Income`` — the same recursion
    the simulator uses. Catches the placeholder-A1 bug if it ever
    regresses.
    """
    import re
    import openpyxl
    wb = openpyxl.load_workbook("valuation_model.xlsx")
    ws = wb["Pro Forma IS & BS"]
    print("Excel formula audit (Pro Forma BS rows 25 / 26):")
    issues = 0
    for r, label, ni_row in [(25, "RE", 15), (26, "SE", 15)]:
        # Projected columns are E (col 5) through I (col 9).
        for c in range(5, 10):
            f = ws.cell(r, c).value
            if not isinstance(f, str) or not f.startswith("="):
                print(f"  Row {r} col {chr(64+c)}: not a formula ({f!r})")
                issues += 1
                continue
            prior = chr(64 + c - 1) + str(r)        # e.g. D25
            ni    = chr(64 + c) + str(ni_row)       # e.g. E15
            expected = f"={prior}+{ni}"
            if f != expected:
                print(f"  Row {r} col {chr(64+c)}: expected {expected}, "
                      f"got {f}")
                issues += 1
            else:
                print(f"  Row {r} col {chr(64+c)}: {f}  OK")
    return issues == 0


if __name__ == "__main__":
    ok = simulate(Path("sample_input.xlsx"))
    print()
    formulas_ok = check_excel_formulas_match()
    print("\nVERDICT:",
          "PASS" if ok and formulas_ok
          else "FAIL — see issues above")
    raise SystemExit(0 if (ok and formulas_ok) else 1)
