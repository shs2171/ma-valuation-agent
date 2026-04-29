"""Read the analyst-filled input template and validate it."""
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

from schema import (
    PER_YEAR_SECTIONS,
    SCALAR_SECTIONS,
    YEARS,
    compute_input_layout,
)


class InputError(Exception):
    pass


@dataclass
class InputData:
    years: list[str] = field(default_factory=lambda: list(YEARS))
    # per_year[section][label] -> [v_2023, v_2024, v_2025]
    per_year: dict[str, dict[str, list[float]]] = field(default_factory=dict)
    # scalars[section][label] -> float
    scalars: dict[str, dict[str, float]] = field(default_factory=dict)

    def iv(self, section, label, year_idx):
        """Convenience accessor for a per-year value."""
        return self.per_year[section][label][year_idx]

    def sv(self, section, label):
        """Convenience accessor for a scalar value."""
        return self.scalars[section][label]


def _coerce_number(value, where):
    if value is None or value == "":
        raise InputError(f"Missing value at {where}")
    if isinstance(value, bool):
        raise InputError(f"Boolean not allowed at {where}")
    if not isinstance(value, (int, float)):
        try:
            return float(value)
        except (TypeError, ValueError):
            raise InputError(f"Non-numeric value '{value}' at {where}")
    return float(value)


def read_and_validate(path: Path) -> InputData:
    """Read the template, validate, and return an InputData bundle."""
    if not path.exists():
        raise InputError(f"Input file not found: {path}")

    wb = openpyxl.load_workbook(str(path), data_only=True)
    if "Inputs" in wb.sheetnames:
        ws = wb["Inputs"]
    else:
        ws = wb.active

    layout = compute_input_layout()
    data = InputData()

    # Verify column headers (FY2023..FY2025)
    yr_row = layout[("__year_header__",)] + 1  # openpyxl is 1-indexed
    for i, expected in enumerate(YEARS):
        cell = ws.cell(yr_row, 2 + i).value  # column B is index 2
        if str(cell).strip() != expected:
            raise InputError(
                f"Year header mismatch at row {yr_row} col {2+i}: "
                f"got '{cell}', expected '{expected}'"
            )

    # Per-year sections
    for section, rows in PER_YEAR_SECTIONS:
        data.per_year[section] = {}
        # Verify section header
        sec_row = layout[("__section__", section)] + 1
        if str(ws.cell(sec_row, 1).value).strip() != section:
            raise InputError(
                f"Expected section header '{section}' at row {sec_row}, "
                f"got '{ws.cell(sec_row, 1).value}'"
            )
        for label in rows:
            r = layout[(section, label)] + 1
            actual_label = str(ws.cell(r, 1).value).strip()
            if actual_label != label:
                raise InputError(
                    f"Expected label '{label}' at row {r}, got '{actual_label}'"
                )
            values = []
            for i, year in enumerate(YEARS):
                v = ws.cell(r, 2 + i).value
                v = _coerce_number(v, f"row {r} ({label}) / {year}")
                values.append(v)
            data.per_year[section][label] = values

    # Scalar sections
    for section, rows in SCALAR_SECTIONS:
        data.scalars[section] = {}
        sec_row = layout[("__section__", section)] + 1
        if str(ws.cell(sec_row, 1).value).strip() != section:
            raise InputError(
                f"Expected section header '{section}' at row {sec_row}, "
                f"got '{ws.cell(sec_row, 1).value}'"
            )
        for label, fmt_kind, _desc in rows:
            r = layout[(section, label)] + 1
            actual_label = str(ws.cell(r, 1).value).strip()
            if actual_label != label:
                raise InputError(
                    f"Expected label '{label}' at row {r}, got '{actual_label}'"
                )
            v = ws.cell(r, 2).value  # scalar in column B
            v = _coerce_number(v, f"row {r} ({label})")
            if fmt_kind == "pct" and not (0 <= v <= 1):
                raise InputError(
                    f"{label} = {v} should be a decimal between 0 and 1 "
                    f"(e.g. 0.10 for 10%)"
                )
            data.scalars[section][label] = v

    _cross_check(data)
    _print_quality_summary(data)
    return data


def _cross_check(data: InputData):
    """Cross-validate ratios and sanity-check working-capital days."""
    errs = []
    for i, year in enumerate(YEARS):
        rev = data.iv("INCOME STATEMENT", "Revenue", i)
        cogs = data.iv("INCOME STATEMENT", "COGS", i)
        gp = data.iv("INCOME STATEMENT", "Gross Profit", i)
        sga = data.iv("INCOME STATEMENT", "SG&A", i)
        da = data.iv("INCOME STATEMENT", "D&A", i)
        ebit = data.iv("INCOME STATEMENT", "EBIT", i)

        if abs((rev - cogs) - gp) > max(0.5, 0.005 * abs(rev)):
            errs.append(
                f"{year}: Gross Profit ({gp:.1f}) != Revenue - COGS "
                f"({rev - cogs:.1f})"
            )
        if abs((gp - sga - da) - ebit) > max(0.5, 0.005 * abs(rev)):
            errs.append(
                f"{year}: EBIT ({ebit:.1f}) != Gross Profit - SG&A - D&A "
                f"({gp - sga - da:.1f})"
            )

        for label in [
            "DSO (Days Sales Outstanding)",
            "DIO (Days Inventory Outstanding)",
            "DPO (Days Payable Outstanding)",
        ]:
            d = data.iv("WORKING CAPITAL DRIVERS", label, i)
            if not (1 <= d <= 365):
                errs.append(f"{year}: {label} = {d} outside 1-365")

        if rev <= 0:
            errs.append(f"{year}: Revenue must be positive (got {rev})")

    if errs:
        raise InputError("Validation failed:\n  - " + "\n  - ".join(errs))


def _print_quality_summary(data: InputData):
    """Print a one-screen data quality summary before model generation."""
    print("=" * 64)
    print(" DATA QUALITY SUMMARY")
    print("=" * 64)
    rev = data.per_year["INCOME STATEMENT"]["Revenue"]
    print(f"  Years loaded             : {', '.join(data.years)}")
    print(f"  Revenue trajectory ($mm) : "
          f"{rev[0]:,.1f} -> {rev[1]:,.1f} -> {rev[2]:,.1f}")
    cagr = (rev[-1] / rev[0]) ** (1 / (len(rev) - 1)) - 1
    print(f"  Implied revenue CAGR     : {cagr * 100:.1f}%")
    gm_last = (rev[-1] - data.iv("INCOME STATEMENT", "COGS", -1)) / rev[-1]
    print(f"  FY2025 gross margin      : {gm_last * 100:.1f}%")
    debt = data.iv("BALANCE SHEET", "Total Debt", -1)
    print(f"  FY2025 total debt ($mm)  : {debt:,.1f}")
    print(f"  WACC                     : "
          f"{data.sv('VALUATION ASSUMPTIONS', 'WACC') * 100:.2f}%")
    print(f"  Terminal growth          : "
          f"{data.sv('VALUATION ASSUMPTIONS', 'Terminal Growth Rate') * 100:.2f}%")
    print(f"  Exit multiple            : "
          f"{data.sv('VALUATION ASSUMPTIONS', 'Exit Multiple'):.1f}x")
    print(f"  Tax rate                 : "
          f"{data.sv('VALUATION ASSUMPTIONS', 'Tax Rate') * 100:.1f}%")
    print("  All ratio cross-checks   : PASSED")
    print("=" * 64)
