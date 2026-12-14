from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
import re

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .config import GearConfig
from .matcher import get_merged_or_cell_value, is_subtotal_or_meta_station
from .utils import normalize_header, normalize_tank_name


DIVISOR_PATTERN = re.compile(r"/\s*(\d+(?:\.\d+)?)\s*\)?\s*$")
CELL_REF_PATTERN = re.compile(r"\$?[A-Z]{1,3}\$?\d+")


@dataclass(frozen=True)
class TotalColumnSpec:
    col_idx: int
    label: str
    fuel: str  # "PMS" or "AGO"
    is_regional: bool
    source_tank_cols: list[int]
    regional_total_cols_for_fuel: list[int]


def expected_gear_rate_for_fuel(fuel: str) -> str:
    """Returns '0.055' (5.5%) for PMS and '0.0775' (7.75%) for AGO."""
    return "0.055" if fuel.upper().startswith("PMS") else "0.0775"


def extract_divisor(formula: str | None) -> int:
    if not formula or not isinstance(formula, str):
        return 0
    match = DIVISOR_PATTERN.search(formula)
    if not match:
        return 0
    return int(Decimal(match.group(1)))


def extract_formula_refs(formula: str | None) -> list[str]:
    if not formula or not isinstance(formula, str):
        return []
    return CELL_REF_PATTERN.findall(formula)


def build_average_formula(
    previous_formula: str | None,
    column_index: int,
    today_gear_percent_row: int,
    meter_sales: Decimal | None,
) -> str:
    refs = extract_formula_refs(previous_formula)
    today_ref = f"{get_column_letter(column_index)}{today_gear_percent_row}"
    if today_ref not in refs:
        refs.append(today_ref)
    divisor = extract_divisor(previous_formula)
    if meter_sales is not None and meter_sales > 0:
        divisor += 1
    if divisor <= 0:
        divisor = 1 if meter_sales is not None and meter_sales > 0 else max(len(refs), 1)
    return f"=({'+'.join(refs)})/{divisor}"


def discover_total_column_specs(sheet: Worksheet, tank_row: int) -> list[TotalColumnSpec]:
    """Discovers both regional subtotal columns (LAGOS/OGUN/OYO TOTAL) and overall TOTAL columns."""
    station_row = tank_row - 1
    region_row = tank_row - 2
    if station_row < 1:
        return []

    max_c = sheet.max_column or 1
    all_fuel_tank_cols: dict[str, list[int]] = {"PMS": [], "AGO": []}
    current_segment_tanks: dict[str, list[int]] = {"PMS": [], "AGO": []}

    # Group contiguous subtotal columns (e.g. CZ:DA for LAGOS TOTAL) so both AGO & PMS share the segment
    raw_groups: list[tuple[str, str, list[tuple[int, str]], dict[str, list[int]]]] = []
    c = 2
    while c <= max_c:
        st_raw = get_merged_or_cell_value(sheet, station_row, c)
        st_hdr = normalize_header(st_raw)
        reg_hdr = normalize_header(get_merged_or_cell_value(sheet, region_row, c)) if region_row >= 1 else ""
        t_hdr = normalize_header(sheet.cell(tank_row, c).value).replace("AG0", "AGO")

        if st_hdr and ("TOTAL" in st_hdr or st_hdr == "OVERALL") and t_hdr in {"PMS", "AGO"}:
            group_cols: list[tuple[int, str]] = []
            group_label = st_hdr
            group_reg = reg_hdr
            while c <= max_c:
                next_st = normalize_header(get_merged_or_cell_value(sheet, station_row, c))
                next_t = normalize_header(sheet.cell(tank_row, c).value).replace("AG0", "AGO")
                if next_st == group_label and next_t in {"PMS", "AGO"}:
                    group_cols.append((c, next_t))
                    c += 1
                else:
                    break
            seg_snapshot = {
                "PMS": list(current_segment_tanks["PMS"]),
                "AGO": list(current_segment_tanks["AGO"]),
            }
            raw_groups.append((group_label, group_reg, group_cols, seg_snapshot))
            current_segment_tanks = {"PMS": [], "AGO": []}
            continue

        is_explicit_meta = st_raw not in (None, "") and is_subtotal_or_meta_station(st_raw)
        has_numbered_tank = bool(re.search(r"\b(PMS|AGO)\s*\d+\b", t_hdr))
        if not is_explicit_meta and t_hdr and (st_raw not in (None, "") or has_numbered_tank):
            norm_tank = normalize_tank_name(t_hdr)
            if norm_tank:
                fuel_key = "PMS" if norm_tank.startswith("PMS") else "AGO"
                all_fuel_tank_cols[fuel_key].append(c)
                current_segment_tanks[fuel_key].append(c)
        c += 1

    # Classify each total group as regional vs overall
    has_explicit_regional_groups = any(
        lbl != "TOTAL" and any(r in lbl or r in reg for r in ("LAGOS", "OGUN", "OYO"))
        for lbl, reg, _, seg in raw_groups
        if seg["PMS"] or seg["AGO"]
    )

    regional_cols_by_fuel: dict[str, list[int]] = {"PMS": [], "AGO": []}
    preliminary: list[tuple[int, str, str, bool, list[int]]] = []

    for lbl, reg, g_cols, seg in raw_groups:
        is_reg = bool(
            has_explicit_regional_groups
            and (seg["PMS"] or seg["AGO"])
            and lbl != "TOTAL"
            and reg != "OVERALL"
        )
        for col_idx, fuel in g_cols:
            if is_reg:
                regional_cols_by_fuel[fuel].append(col_idx)
                preliminary.append((col_idx, lbl, fuel, True, seg[fuel]))
            else:
                preliminary.append((col_idx, lbl, fuel, False, all_fuel_tank_cols[fuel]))

    return [
        TotalColumnSpec(
            col_idx=col_idx,
            label=lbl,
            fuel=fuel,
            is_regional=is_reg,
            source_tank_cols=src_cols,
            regional_total_cols_for_fuel=([] if is_reg else list(regional_cols_by_fuel[fuel])),
        )
        for col_idx, lbl, fuel, is_reg, src_cols in preliminary
    ]


def build_total_formulas(
    sheet: Worksheet,
    config: GearConfig,
    prior_gear_percent_rows: list[int] | None = None,
) -> list[dict[str, str]]:
    """Generates and writes regional subtotal and overall total column formulas for PMS and AGO."""
    tank_row = config.header_row_for_tanks or 2
    meter_r = int(config.sales_meter_row)  # type: ignore[arg-type]
    dip_r = int(config.sales_dipping_row)  # type: ignore[arg-type]
    act_r = int(config.actual_gear_row)  # type: ignore[arg-type]
    exp_r = int(config.expected_gear_row)  # type: ignore[arg-type]
    pct_r = int(config.gear_percent_row)  # type: ignore[arg-type]
    avg_r = int(config.average_gear_row)  # type: ignore[arg-type]
    prev_avg_r = config.previous_average_gear_row

    specs = discover_total_column_specs(sheet, tank_row)
    written: list[dict[str, str]] = []

    for spec in specs:
        col_idx = spec.col_idx
        col_letter = get_column_letter(col_idx)
        fuel = spec.fuel

        if not spec.is_regional and spec.regional_total_cols_for_fuel:
            meter_refs = [f"{get_column_letter(rc)}{meter_r}" for rc in spec.regional_total_cols_for_fuel]
            dip_refs = [f"{get_column_letter(rc)}{dip_r}" for rc in spec.regional_total_cols_for_fuel]
        else:
            meter_refs = [f"{get_column_letter(tc)}{meter_r}" for tc in spec.source_tank_cols]
            dip_refs = [f"{get_column_letter(tc)}{dip_r}" for tc in spec.source_tank_cols]

        meter_formula = ("=" + "+".join(meter_refs)) if meter_refs else None
        dipping_formula = ("=" + "+".join(dip_refs)) if dip_refs else None

        if meter_formula:
            sheet.cell(meter_r, col_idx).value = meter_formula
        if dipping_formula:
            sheet.cell(dip_r, col_idx).value = dipping_formula

        rate = expected_gear_rate_for_fuel(fuel)
        sheet.cell(act_r, col_idx).value = f"={col_letter}{meter_r}-{col_letter}{dip_r}"
        sheet.cell(exp_r, col_idx).value = f"={col_letter}{meter_r}*{rate}"
        sheet.cell(pct_r, col_idx).value = f"={col_letter}{act_r}/{col_letter}{exp_r}*100"

        if prior_gear_percent_rows:
            all_pct_rows = list(prior_gear_percent_rows)
            if pct_r not in all_pct_rows:
                all_pct_rows.append(pct_r)
            refs = [f"{col_letter}{r}" for r in all_pct_rows]
            average_formula = f"=({'+'.join(refs)})/{len(refs)}"
        else:
            prev_avg = sheet.cell(prev_avg_r, col_idx).value if prev_avg_r else None
            average_formula = _build_total_average_formula(prev_avg, col_idx, pct_r)

        sheet.cell(avg_r, col_idx).value = average_formula

        written.append({
            "column": col_letter,
            "label": spec.label,
            "fuel": fuel,
            "meter_formula": meter_formula or "",
            "average_formula": average_formula,
        })

    return written


def _build_total_average_formula(previous_formula: object, col_idx: int, gear_percent_row: int) -> str:
    previous_text = previous_formula if isinstance(previous_formula, str) else None
    refs = extract_formula_refs(previous_text)
    today_ref = f"{get_column_letter(col_idx)}{gear_percent_row}"
    if today_ref not in refs:
        refs.append(today_ref)
    divisor = extract_divisor(previous_text) + 1
    if divisor <= 0:
        divisor = max(len(refs), 1)
    return f"=({'+'.join(refs)})/{divisor}"
