from __future__ import annotations

from copy import copy, deepcopy
from pathlib import Path
import re
import tempfile
from typing import Any

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from core.sales.regional_splitter import CANONICAL_STATION_REGIONS
from .formulas import discover_total_column_specs, expected_gear_rate_for_fuel
from .layout import (
    DEFAULT_TANK_NUM_FMT,
    DEFAULT_TOTAL_NUM_FMT,
    ReportBlockInfo,
    ResolvedGearLayout,
    scan_report_blocks,
)
from .matcher import _normalize_station_name, _station_blocks, get_merged_or_cell_value
from .utils import normalize_tank_name


GEAR_REGION_ORDER: tuple[str, ...] = ("lagos", "ogun", "oyo")

GEAR_REGION_META: dict[str, dict[str, str]] = {
    "lagos": {
        "title": "Lagos",
        "banner": "LAGOS",
        "total_header": "LAGOS TOTAL",
    },
    "ogun": {
        "title": "Ogun",
        "banner": "OGUN",
        "total_header": "OGUN TOTAL",
    },
    "oyo": {
        "title": "Oyo",
        "banner": "OYO",
        "total_header": "OYO TOTAL",
    },
}

FORMULA_CELL_REF_RE = re.compile(r"(\$?)([A-Z]{1,3})(\$?\d+)")


def _detect_region_token(text: Any) -> str | None:
    if text is None:
        return None
    upper = str(text).strip().upper()
    if not upper:
        return None
    if "LAGOS" in upper:
        return "lagos"
    if "OGUN" in upper:
        return "ogun"
    if "OYO" in upper:
        return "oyo"
    return None


def _resolve_canonical_region(station_name: str) -> str | None:
    norm_key = _normalize_station_name(station_name)
    if not norm_key:
        return None
    if norm_key in CANONICAL_STATION_REGIONS:
        return CANONICAL_STATION_REGIONS[norm_key]
    if f"{norm_key} 1" in CANONICAL_STATION_REGIONS:
        return CANONICAL_STATION_REGIONS[f"{norm_key} 1"]

    prefix_matches = {
        reg
        for c_key, reg in CANONICAL_STATION_REGIONS.items()
        if c_key.startswith(f"{norm_key} ") or norm_key.startswith(f"{c_key} ")
    }
    if len(prefix_matches) == 1:
        return next(iter(prefix_matches))
    return None


def _copy_style(src_cell: Any, dst_cell: Any) -> None:
    if src_cell is not None and src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _remap_formula_columns(formula: Any, col_letter_map: dict[str, str]) -> Any:
    if not isinstance(formula, str) or not formula.strip().startswith("="):
        return formula

    def _replace(match: re.Match[str]) -> str:
        dollar_col, col_let, row_part = match.group(1), match.group(2), match.group(3)
        mapped_col = col_letter_map.get(col_let, col_let)
        return f"{dollar_col}{mapped_col}{row_part}"

    return FORMULA_CELL_REF_RE.sub(_replace, formula)


def _classify_station_blocks_by_region(
    src_ws: Worksheet,
    tank_row: int,
) -> tuple[
    dict[str, list[tuple[int, int, str]]],
    dict[str, dict[str, int]],
    dict[str, int],
]:
    """Groups station blocks into ('lagos', 'ogun', 'oyo') and finds donor total columns."""
    station_row = tank_row - 1
    region_row = tank_row - 2
    blocks = _station_blocks(src_ws, station_row, tank_row=tank_row) if station_row >= 1 else []
    total_specs = discover_total_column_specs(src_ws, tank_row)

    regional_total_cols: dict[str, dict[str, int]] = {r: {} for r in GEAR_REGION_ORDER}
    overall_total_cols: dict[str, int] = {}
    ordered_reg_boundaries: list[tuple[int, str]] = []

    for spec in total_specs:
        if spec.is_regional:
            reg_key = _detect_region_token(spec.label)
            if reg_key:
                regional_total_cols[reg_key][spec.fuel] = spec.col_idx
                ordered_reg_boundaries.append((spec.col_idx, reg_key))
        else:
            overall_total_cols[spec.fuel] = spec.col_idx

    ordered_reg_boundaries.sort(key=lambda item: item[0])

    region_blocks: dict[str, list[tuple[int, int, str]]] = {r: [] for r in GEAR_REGION_ORDER}
    for s_col, e_col, st_name in blocks:
        reg_key: str | None = None

        # 1. Check v2 Row 1 REGIONS banner
        if region_row >= 1:
            for c in range(s_col, e_col + 1):
                reg_key = _detect_region_token(get_merged_or_cell_value(src_ws, region_row, c))
                if reg_key:
                    break

        # 2. Check nearest following regional '* TOTAL' boundary
        if reg_key is None and ordered_reg_boundaries:
            for bound_col, bound_reg in ordered_reg_boundaries:
                if e_col < bound_col:
                    reg_key = bound_reg
                    break

        # 3. Fallback to canonical station-to-region dictionary (for v1 flat templates)
        if reg_key is None:
            reg_key = _resolve_canonical_region(st_name)

        if reg_key in region_blocks:
            region_blocks[reg_key].append((s_col, e_col, st_name))

    return region_blocks, regional_total_cols, overall_total_cols


def _collect_active_blocks(src_ws: Worksheet, layout: ResolvedGearLayout) -> list[ReportBlockInfo]:
    scanned = scan_report_blocks(
        src_ws,
        layout.header_row_for_tanks,
        protected_trailing=layout.protected_last_columns_count,
    )
    active = [
        b
        for b in scanned
        if b.is_populated or b.sales_meter_row == layout.sales_meter_row
    ]
    if not any(b.sales_meter_row == layout.sales_meter_row for b in active):
        active.append(
            ReportBlockInfo(
                sales_meter_row=layout.sales_meter_row,
                sales_dipping_row=layout.sales_dipping_row,
                actual_gear_row=layout.actual_gear_row,
                expected_gear_row=layout.expected_gear_row,
                gear_percent_row=layout.gear_percent_row,
                average_gear_row=layout.average_gear_row,
                month_day=(
                    (layout.report_date.month, layout.report_date.day)
                    if layout.report_date is not None
                    else None
                ),
                date_label_raw=layout.report_date_label,
                is_populated=True,
            )
        )
    active.sort(key=lambda b: b.sales_meter_row)
    return active


def _apply_regional_conditional_formatting(
    src_ws: Worksheet,
    dst_ws: Worksheet,
    active_blocks: list[ReportBlockInfo],
    last_dst_col: int,
) -> None:
    if not active_blocks or last_dst_col < 2:
        return

    last_let = get_column_letter(last_dst_col)
    donor_rules = []
    for cf in src_ws.conditional_formatting:
        if cf.rules:
            donor_rules = [deepcopy(r) for r in cf.rules]
            break

    for blk in active_blocks:
        sqref = f"A{blk.gear_percent_row}:{last_let}{blk.average_gear_row}"
        if donor_rules:
            for rule in donor_rules:
                dst_ws.conditional_formatting.add(sqref, deepcopy(rule))
        else:
            # Fallback standard Gear highlight palette (<1 bold red, 1..89.99 yellow, >=90 green)
            red_font = Font(bold=True, color="FFFF0000")
            yellow_fill = PatternFill(start_color="FFFFFF66", end_color="FFFFFF66", fill_type="solid")
            green_fill = PatternFill(start_color="FF8ED973", end_color="FF8ED973", fill_type="solid")
            dst_ws.conditional_formatting.add(
                sqref,
                CellIsRule(operator="lessThan", formula=["1"], font=red_font),
            )
            dst_ws.conditional_formatting.add(
                sqref,
                CellIsRule(operator="between", formula=["1", "89.99"], fill=yellow_fill),
            )
            dst_ws.conditional_formatting.add(
                sqref,
                CellIsRule(operator="greaterThanOrEqual", formula=["90"], stopIfTrue=True, fill=green_fill),
            )


def _populate_regional_gear_sheet(
    src_ws: Worksheet,
    dst_ws: Worksheet,
    region_key: str,
    st_blocks: list[tuple[int, int, str]],
    active_blocks: list[ReportBlockInfo],
    tank_row: int,
    donor_tot_cols: dict[str, int],
) -> None:
    meta = GEAR_REGION_META[region_key]
    station_row = tank_row - 1
    region_row = tank_row - 2
    max_copy_row = max((b.average_gear_row for b in active_blocks), default=tank_row + 10)

    # Copy row heights
    for r in range(1, max_copy_row + 1):
        src_rd = src_ws.row_dimensions.get(r)
        if src_rd and src_rd.height is not None:
            dst_ws.row_dimensions[r].height = src_rd.height

    # Copy Column A headers, daily labels, styling, and width
    for r in range(1, max_copy_row + 1):
        sc = src_ws.cell(r, 1)
        dc = dst_ws.cell(r, 1, sc.value)
        _copy_style(sc, dc)

    col_a_dim = src_ws.column_dimensions.get("A")
    dst_ws.column_dimensions["A"].width = col_a_dim.width if col_a_dim and col_a_dim.width else 16.5

    # Map station blocks and tank columns left-to-right starting at Column B (2)
    next_dst_col = 2
    mapped_station_spans: list[tuple[int, int, int, str]] = []  # (dst_start, dst_end, donor_src_col, name)
    mapped_tank_cols: list[tuple[int, int]] = []  # (src_col, dst_col)
    src_to_dst_letters: dict[str, str] = {}
    dst_fuel_cols: dict[str, list[int]] = {"AGO": [], "PMS": []}

    for src_start, src_end, st_name in st_blocks:
        block_dst_start = next_dst_col
        donor_hdr_col = src_start
        for src_c in range(src_start, src_end + 1):
            if src_ws.cell(station_row, src_c).value not in (None, ""):
                donor_hdr_col = src_c
            raw_tank = src_ws.cell(tank_row, src_c).value
            norm_tank = normalize_tank_name(raw_tank)
            if not norm_tank or not (norm_tank.startswith("PMS") or norm_tank.startswith("AGO")):
                continue
            dst_c = next_dst_col
            next_dst_col += 1
            mapped_tank_cols.append((src_c, dst_c))
            src_to_dst_letters[get_column_letter(src_c)] = get_column_letter(dst_c)
            fuel_key = "PMS" if norm_tank.startswith("PMS") else "AGO"
            dst_fuel_cols[fuel_key].append(dst_c)

        if next_dst_col > block_dst_start:
            mapped_station_spans.append((block_dst_start, next_dst_col - 1, donor_hdr_col, st_name))

    # Trailing 2 regional summary columns: AGO & PMS
    tot_ago_col = next_dst_col
    tot_pms_col = next_dst_col + 1
    last_dst_col = tot_pms_col

    # 1. Populate Station Headers & Tank Headers
    for dst_start, dst_end, donor_hdr_col, st_name in mapped_station_spans:
        if station_row >= 1:
            donor_st_cell = src_ws.cell(station_row, donor_hdr_col)
            for c in range(dst_start, dst_end + 1):
                cell = dst_ws.cell(station_row, c)
                _copy_style(donor_st_cell, cell)
            dst_ws.cell(station_row, dst_start).value = st_name
            if dst_end > dst_start:
                dst_ws.merge_cells(
                    f"{get_column_letter(dst_start)}{station_row}:{get_column_letter(dst_end)}{station_row}"
                )

    for src_c, dst_c in mapped_tank_cols:
        src_let = get_column_letter(src_c)
        dst_let = get_column_letter(dst_c)

        st_tank_cell = src_ws.cell(tank_row, src_c)
        dt_tank_cell = dst_ws.cell(tank_row, dst_c, st_tank_cell.value)
        _copy_style(st_tank_cell, dt_tank_cell)

        src_cd = src_ws.column_dimensions.get(src_let)
        dst_ws.column_dimensions[dst_let].width = src_cd.width if src_cd and src_cd.width else 8.2

        # Copy all daily report rows and remap tank formula column references
        for r in range(tank_row + 1, max_copy_row + 1):
            sc = src_ws.cell(r, src_c)
            val = _remap_formula_columns(sc.value, src_to_dst_letters)
            dc = dst_ws.cell(r, dst_c, val)
            _copy_style(sc, dc)

    # 2. Populate Trailing Regional TOTAL (AGO & PMS) Headers and Block Formulas
    fallback_donor_col = mapped_tank_cols[-1][0] if mapped_tank_cols else 2
    donor_ago_col = donor_tot_cols.get("AGO", fallback_donor_col)
    donor_pms_col = donor_tot_cols.get("PMS", donor_ago_col)

    if station_row >= 1:
        for col_i, d_col in ((tot_ago_col, donor_ago_col), (tot_pms_col, donor_pms_col)):
            d_cell = dst_ws.cell(station_row, col_i, meta["total_header"])
            _copy_style(src_ws.cell(station_row, d_col), d_cell)
        dst_ws.merge_cells(
            f"{get_column_letter(tot_ago_col)}{station_row}:{get_column_letter(tot_pms_col)}{station_row}"
        )

    for col_i, fuel_lbl, d_col in (
        (tot_ago_col, "AGO", donor_ago_col),
        (tot_pms_col, "PMS", donor_pms_col),
    ):
        col_let = get_column_letter(col_i)
        th_cell = dst_ws.cell(tank_row, col_i, fuel_lbl)
        _copy_style(src_ws.cell(tank_row, d_col), th_cell)
        d_cd = src_ws.column_dimensions.get(get_column_letter(d_col))
        dst_ws.column_dimensions[col_let].width = d_cd.width if d_cd and d_cd.width else 12.5

    running_pct_rows: list[int] = []
    for blk in active_blocks:
        running_pct_rows.append(blk.gear_percent_row)
        block_rows = [
            blk.sales_meter_row,
            blk.sales_dipping_row,
            blk.actual_gear_row,
            blk.expected_gear_row,
            blk.gear_percent_row,
            blk.average_gear_row,
        ]
        for col_i, fuel_lbl, d_col in (
            (tot_ago_col, "AGO", donor_ago_col),
            (tot_pms_col, "PMS", donor_pms_col),
        ):
            col_let = get_column_letter(col_i)
            f_cols = dst_fuel_cols[fuel_lbl]
            rate = expected_gear_rate_for_fuel(fuel_lbl)

            meter_f = ("=" + "+".join(f"{get_column_letter(c)}{blk.sales_meter_row}" for c in f_cols)) if f_cols else 0
            dip_f = ("=" + "+".join(f"{get_column_letter(c)}{blk.sales_dipping_row}" for c in f_cols)) if f_cols else 0
            act_f = f"={col_let}{blk.sales_meter_row}-{col_let}{blk.sales_dipping_row}"
            exp_f = f"={col_let}{blk.sales_meter_row}*{rate}"
            pct_f = f"={col_let}{blk.actual_gear_row}/{col_let}{blk.expected_gear_row}*100"
            avg_refs = [f"{col_let}{r}" for r in running_pct_rows]
            avg_f = f"=({'+'.join(avg_refs)})/{len(avg_refs)}"

            formulas_for_block = [meter_f, dip_f, act_f, exp_f, pct_f, avg_f]
            for offset, (r_idx, f_val) in enumerate(zip(block_rows, formulas_for_block)):
                dc = dst_ws.cell(r_idx, col_i, f_val)
                donor_c = src_ws.cell(r_idx, d_col)
                _copy_style(donor_c, dc)
                if not dc.number_format or dc.number_format == "General":
                    dc.number_format = DEFAULT_TOTAL_NUM_FMT if offset < 4 else DEFAULT_TANK_NUM_FMT

    # 3. Populate Top Regional Banner Row (when tank_row >= 3)
    if region_row >= 1:
        if not dst_ws.cell(region_row, 1).value:
            dst_ws.cell(region_row, 1, "REGIONS")
        banner_fill = PatternFill(fill_type="solid", fgColor="C1E5F5")
        bold_font = Font(bold=True)
        center_align = Alignment(horizontal="center", vertical="center")
        donor_reg_cell = src_ws.cell(region_row, st_blocks[0][0])

        for c in range(2, last_dst_col + 1):
            bc = dst_ws.cell(region_row, c)
            if donor_reg_cell.has_style:
                _copy_style(donor_reg_cell, bc)
            else:
                bc.fill = banner_fill
                bc.font = bold_font
                bc.alignment = center_align

        top_banner_cell = dst_ws.cell(region_row, 2, meta["banner"])
        if not top_banner_cell.font or not top_banner_cell.font.bold:
            top_banner_cell.font = bold_font
        top_banner_cell.alignment = center_align
        if last_dst_col > 2:
            dst_ws.merge_cells(f"B{region_row}:{get_column_letter(last_dst_col)}{region_row}")

    # 4. Apply green/yellow/red conditional formatting & freeze header panes
    _apply_regional_conditional_formatting(src_ws, dst_ws, active_blocks, last_dst_col)
    dst_ws.freeze_panes = f"B{tank_row + 1}"


def generate_regional_gear_workbooks(
    src_ws: Worksheet,
    layout: ResolvedGearLayout,
) -> dict[str, Path]:
    """Splits the populated Master Gear sheet into 3 standalone regional workbooks: Lagos, Ogun, and Oyo."""
    tank_row = layout.header_row_for_tanks
    region_blocks, regional_total_cols, overall_total_cols = _classify_station_blocks_by_region(
        src_ws, tank_row
    )
    active_blocks = _collect_active_blocks(src_ws, layout)

    regional_paths: dict[str, Path] = {}

    for region_key in GEAR_REGION_ORDER:
        st_blocks = region_blocks.get(region_key, [])
        if not st_blocks:
            continue

        reg_wb = openpyxl.Workbook()
        dst_ws = reg_wb.active
        dst_ws.title = src_ws.title

        donor_tots = regional_total_cols.get(region_key) or overall_total_cols
        _populate_regional_gear_sheet(
            src_ws=src_ws,
            dst_ws=dst_ws,
            region_key=region_key,
            st_blocks=st_blocks,
            active_blocks=active_blocks,
            tank_row=tank_row,
            donor_tot_cols=donor_tots,
        )

        with tempfile.NamedTemporaryFile(
            delete=False,
            suffix=".xlsx",
            prefix=f"GEAR_REPORT_{region_key.upper()}_",
        ) as reg_tmp:
            reg_path = Path(reg_tmp.name)
        reg_wb.save(reg_path)
        reg_wb.close()
        regional_paths[region_key] = reg_path

    return regional_paths
