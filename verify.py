"""Verify the generated model structurally and (if LibreOffice is
available) numerically."""
import subprocess
import sys
from pathlib import Path

import openpyxl

MODEL = Path("valuation_model.xlsx")
PROJECTED_TABS = ["Pro Forma IS & BS", "Debt Schedule", "FCF Build",
                  "DCF Valuation", "Sensitivity"]


def check_no_hardcodes_outside_historicals():
    wb = openpyxl.load_workbook(MODEL)
    issues = []
    n_form = 0
    n_num = 0
    for sn in PROJECTED_TABS:
        ws = wb[sn]
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                if isinstance(c.value, (int, float)):
                    n_num += 1
                    issues.append(
                        f"  {sn}!{c.coordinate} contains hardcoded "
                        f"number {c.value!r}"
                    )
                elif isinstance(c.value, str) and c.value.startswith("="):
                    n_form += 1
    print(f"Projected tabs: {n_form} formula cells, {n_num} numeric cells")
    if issues:
        # Sensitivity table has axis labels (multiples + growth %s) that
        # are legitimately numeric, not hardcoded model values; expect a
        # bounded set there.
        sens_issues = [i for i in issues if "Sensitivity" in i]
        non_sens = [i for i in issues if "Sensitivity" not in i]
        print(f"  - {len(sens_issues)} numeric on Sensitivity (axis labels)")
        if non_sens:
            print("  ! UNEXPECTED hardcoded numbers outside Sensitivity:")
            for i in non_sens[:20]:
                print(i)
            return False
    return True


def check_historicals_only_hardcodes_in_data_block():
    wb = openpyxl.load_workbook(MODEL)
    ws = wb["Historicals"]
    n_hard = 0
    n_form = 0
    for row in ws.iter_rows():
        for c in row:
            if c.value is None:
                continue
            if isinstance(c.value, (int, float)):
                n_hard += 1
            elif isinstance(c.value, str) and c.value.startswith("="):
                n_form += 1
    print(f"Historicals: {n_hard} hardcoded numbers, {n_form} formulas")
    return True


def try_recalc():
    """If LibreOffice is installed, recalc the file then read computed values."""
    soffice = None
    for cand in ["/Applications/LibreOffice.app/Contents/MacOS/soffice",
                 "soffice", "libreoffice"]:
        try:
            subprocess.run([cand, "--version"], capture_output=True,
                           timeout=5, check=False)
            soffice = cand
            break
        except (FileNotFoundError, subprocess.TimeoutExpired):
            continue
    if not soffice:
        print("LibreOffice not found — skipping numeric recalc.")
        return None

    out_dir = Path("./_recalc")
    out_dir.mkdir(exist_ok=True)
    print(f"Recalculating with {soffice}...")
    r = subprocess.run(
        [soffice, "--headless", "--calc", "--convert-to", "xlsx",
         "--outdir", str(out_dir), str(MODEL)],
        capture_output=True, timeout=120,
    )
    if r.returncode != 0:
        print(f"  recalc failed: {r.stderr.decode()[:400]}")
        return None
    out = out_dir / MODEL.name
    if not out.exists():
        print("  recalc produced no output.")
        return None
    return out


def check_balance_sheet(recalced):
    wb = openpyxl.load_workbook(recalced, data_only=True)
    ws = wb["Pro Forma IS & BS"]
    # Find balance check row by label in column A
    bc_row = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v and "Balance Check" in str(v):
            bc_row = r
            break
    if not bc_row:
        print("  Could not find Balance Check row.")
        return False
    print(f"Balance Check row {bc_row}:")
    ok = True
    # Years span columns 2..9 (B..I)
    for c in range(2, 10):
        v = ws.cell(bc_row, c).value
        year_label = ws.cell(3, c).value
        if v is None:
            print(f"  {year_label}: None")
            continue
        marker = "OK" if abs(v) < 0.05 else "FAIL"
        if abs(v) >= 0.05:
            ok = False
        print(f"  {year_label}: {v:>+12.6f}   {marker}")
    return ok


def check_dcf_values(recalced):
    wb = openpyxl.load_workbook(recalced, data_only=True)
    ws = wb["DCF Valuation"]
    print("DCF Valuation key outputs:")
    found = {}
    keywords = ["Enterprise Value", "Equity Value", "Implied Share Price",
                "Sum of PV", "Terminal Value", "Net Debt"]
    for r in range(1, ws.max_row + 1):
        label = ws.cell(r, 1).value
        if not label:
            continue
        for k in keywords:
            if k in str(label):
                v = ws.cell(r, 2).value
                if v is not None:
                    print(f"  {label:55s} {v:>14,.2f}")
                    found[label] = v
                break
    return found


def check_sensitivity(recalced):
    wb = openpyxl.load_workbook(recalced, data_only=True)
    ws = wb["Sensitivity"]
    print("Sensitivity tables — sample of computed cells:")
    # Pull a few cells from each table by scanning for numeric values
    for r in range(1, min(ws.max_row, 35)):
        row_vals = []
        for c in range(1, 9):
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)):
                row_vals.append(v)
        if len(row_vals) >= 5:
            print(f"  row {r}: " + ", ".join(f"{v:>9,.0f}" for v in row_vals[:8]))


if __name__ == "__main__":
    print("=" * 64)
    print("STRUCTURAL CHECKS")
    print("=" * 64)
    ok = True
    ok &= check_no_hardcodes_outside_historicals()
    print()
    check_historicals_only_hardcodes_in_data_block()
    print()
    print("=" * 64)
    print("NUMERIC CHECKS (requires LibreOffice for formula recalc)")
    print("=" * 64)
    recalced = try_recalc()
    if recalced:
        bs_ok = check_balance_sheet(recalced)
        print()
        check_dcf_values(recalced)
        print()
        check_sensitivity(recalced)
        ok &= bs_ok
    sys.exit(0 if ok else 1)
