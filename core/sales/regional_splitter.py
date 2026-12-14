from __future__ import annotations

from copy import copy
from pathlib import Path
import tempfile
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from .config import SalesConfig
from .matcher import (
    _normalize_sales_station_key,
    build_date_row_map,
    detect_header_row,
    is_subtotal_or_meta_header,
)

REGION_ORDER: tuple[str, ...] = ("ogun", "lagos", "oyo")

REGION_META: dict[str, dict[str, str]] = {
    "ogun": {
        "title": "Ogun",
        "banner": "OGUN REGION",
        "total_header": "OGUN TOTAL",
    },
    "lagos": {
        "title": "Lagos",
        "banner": "LAGOS REGION",
        "total_header": "LAGOS TOTAL",
    },
    "oyo": {
        "title": "Oyo",
        "banner": "OYO & ENVIRONS REGION",
        "total_header": "OYO TOTAL",
    },
}

# Canonical station-to-region fallback dictionary (covers all 61 stations across v1 & v2 + CNG)
CANONICAL_STATION_REGIONS: dict[str, str] = {
    # Lagos (23 stations + IKORODU v1 alias)
    **{
        k: "lagos"
        for k in (
            "AGEGE", "AJAH", "ELEKO 1", "ELEKO 2", "EPE 1", "EPE 2",
            "IBA 1", "IBA 2", "IGANDO", "IGBOGBO", "IJEGUN 1", "IJEGUN 2",
            "IMOTA 1", "IMOTA 2", "IPAJA", "ISASHI", "ITAMAGA", "JAH MICHAEL",
            "LEKKI 1", "LEKKI 2", "LEKKI 3", "OGIJO", "OJOGBE IKORODU", "IKORODU",
        )
    },
    # Ogun (17 stations; SAAPADE and SHAPADE both normalize to SAPADE)
    **{
        k: "ogun"
        for k in (
            "AGBARA 1", "AGBARA 2", "ALEGI", "IFO", "IGBESA", "IJEBU 1", "IJEBU 2",
            "INTERCHANGE", "MOWE", "OGERE 1", "OGERE 2", "SAGAM 1", "SAGAM 2",
            "SAGAM 3", "SAGAM 4", "SANGO", "SAPADE",
        )
    },
    # Oyo & Environs (21 stations)
    **{
        k: "oyo"
        for k in (
            "AGODI", "APATA", "BODIJA", "CARGO 1", "CARGO 2", "CHALLENGE",
            "GURU", "IFE 1", "IFE 2", "IFE 3", "IWO 1", "IWO 2", "MONIYA",
            "OGBOMOSO 1", "OGBOMOSO 2", "OJO", "OLOMI 1", "OLOMI 2",
            "OLORUNSOGO", "OYO ILORA", "TOLLGATE",
        )
    },
}


def _detect_region_token(text: str) -> str | None:
    upper = text.strip().upper()
    if not upper:
        return None
    if "LAGOS" in upper:
        return "lagos"
    if "OGUN" in upper:
        return "ogun"
    if "OYO" in upper:
        return "oyo"
    return None


def _find_total_row(ws: Worksheet, after_row: int) -> int | None:
    max_r = ws.max_row or (after_row + 5)
    for r in range(after_row + 1, min(max_r + 1, after_row + 10)):
        if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL":
            return r
    return None


def _copy_cell_style(src_cell: Any, dst_cell: Any) -> None:
    if src_cell is not None and src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _banner_text_at_col(ws: Worksheet, banner_row: int, col: int) -> str:
    if banner_row < 1:
        return ""
    val = ws.cell(banner_row, col).value
    if val not in (None, ""):
        return str(val).strip()
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= banner_row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            mval = ws.cell(rng.min_row, rng.min_col).value
            return str(mval or "").strip()
    return ""


def _analyze_sheet_regions(
    ws: Worksheet,
    header_row: int,
    learned_station_regions: dict[str, str],
) -> tuple[dict[str, list[int]], dict[str, int], int | None]:
    """Maps each region ('ogun', 'lagos', 'oyo') to its station column indices on `ws`.

    Also returns:
      - region_subtotal_col: mapping from region_key -> subtotal column index on `ws` (if present)
      - fallback_total_col: overall or v1 TOTAL column index on `ws` (if present)
    """
    max_c = ws.max_column or 75
    last_hdr_col = 1
    for c in range(2, max_c + 1):
        v = ws.cell(header_row, c).value
        if v is not None and str(v).strip() != "":
            last_hdr_col = c

    region_cols: dict[str, list[int]] = {r: [] for r in REGION_ORDER}
    region_subtotal_col: dict[str, int] = {}
    fallback_total_col: int | None = None

    banner_row = header_row - 1 if header_row > 1 else 0

    # Group contiguous station columns into blocks bounded by '* TOTAL' columns
    current_block_cols: list[tuple[int, str]] = []
    blocks: list[tuple[list[tuple[int, str]], int | None, str]] = []

    for c in range(2, last_hdr_col + 1):
        raw_hdr = ws.cell(header_row, c).value
        hdr = str(raw_hdr).strip() if raw_hdr is not None else ""
        upper_hdr = hdr.upper()

        if not hdr:
            continue
        if "TOTAL" in upper_hdr or upper_hdr == "OVERALL":
            fallback_total_col = c
            if current_block_cols:
                blocks.append((list(current_block_cols), c, upper_hdr))
                current_block_cols = []
        elif not is_subtotal_or_meta_header(hdr):
            current_block_cols.append((c, hdr))

    if current_block_cols:
        blocks.append((list(current_block_cols), None, ""))

    for st_list, sub_col, sub_hdr in blocks:
        # 1. Check if this block explicitly declares a single region via subtotal header or banner row
        explicit_region = _detect_region_token(sub_hdr)
        if explicit_region is None and banner_row >= 1:
            for col_idx, _ in st_list:
                b_txt = _banner_text_at_col(ws, banner_row, col_idx)
                explicit_region = _detect_region_token(b_txt)
                if explicit_region is not None:
                    break

        if explicit_region is not None:
            if sub_col is not None:
                region_subtotal_col[explicit_region] = sub_col
            for col_idx, st_name in st_list:
                region_cols[explicit_region].append(col_idx)
                norm_key = _normalize_sales_station_key(st_name)
                if norm_key:
                    learned_station_regions[norm_key] = explicit_region
        else:
            # Flat layout (v1 or CNG): assign each station column individually via learned or canonical region map
            for col_idx, st_name in st_list:
                norm_key = _normalize_sales_station_key(st_name)
                reg = learned_station_regions.get(norm_key) or CANONICAL_STATION_REGIONS.get(norm_key)
                if reg in region_cols:
                    region_cols[reg].append(col_idx)

    return region_cols, region_subtotal_col, fallback_total_col


def _populate_regional_sheet(
    src_ws: Worksheet,
    dst_ws: Worksheet,
    sheet_name: str,
    region_key: str,
    header_row: int,
    date_rows: list[int],
    st_cols: list[int],
    style_total_col: int | None,
    has_horizontal_total: bool,
) -> None:
    """Populates a regional worksheet with DATE, regional station columns, dynamic regional TOTAL, and styling."""
    first_data_row = date_rows[0]
    last_data_row = date_rows[-1]
    total_row = _find_total_row(src_ws, last_data_row)
    max_copy_row = total_row if total_row is not None else last_data_row
    meta = REGION_META[region_key]

    # Copy row heights
    for r in range(1, max_copy_row + 1):
        src_rd = src_ws.row_dimensions.get(r)
        if src_rd and src_rd.height is not None:
            dst_ws.row_dimensions[r].height = src_rd.height

    # 1. Column A (DATE + dates + bottom TOTAL label)
    for r in range(header_row, max_copy_row + 1):
        sc = src_ws.cell(r, 1)
        dc = dst_ws.cell(r, 1, sc.value)
        _copy_cell_style(sc, dc)

    col_a_dim = src_ws.column_dimensions.get("A")
    dst_ws.column_dimensions["A"].width = (col_a_dim.width if col_a_dim and col_a_dim.width else 13)

    # 2. Station Columns (B .. N+1)
    for dst_col_idx, src_col_idx in enumerate(st_cols, start=2):
        dst_let = get_column_letter(dst_col_idx)
        src_let = get_column_letter(src_col_idx)

        # Header cell
        sh = src_ws.cell(header_row, src_col_idx)
        dh = dst_ws.cell(header_row, dst_col_idx, sh.value)
        _copy_cell_style(sh, dh)

        # Daily sales cells
        ref_data_cell = src_ws.cell(first_data_row, src_col_idx)
        for r in range(first_data_row, last_data_row + 1):
            sc = src_ws.cell(r, src_col_idx)
            val = sc.value
            if isinstance(val, str) and val.strip().startswith("="):
                val = None
            dc = dst_ws.cell(r, dst_col_idx, val)
            _copy_cell_style(sc if sc.has_style else ref_data_cell, dc)

        # Bottom TOTAL cell
        if total_row is not None:
            st_tot_src = src_ws.cell(total_row, src_col_idx)
            dt = dst_ws.cell(
                total_row,
                dst_col_idx,
                f"=SUM({dst_let}{first_data_row}:{dst_let}{last_data_row})",
            )
            _copy_cell_style(st_tot_src if st_tot_src.has_style else ref_data_cell, dt)
            if not dt.number_format or dt.number_format == "General":
                dt.number_format = ref_data_cell.number_format or "#,##0.00"

        src_cd = src_ws.column_dimensions.get(src_let)
        dst_ws.column_dimensions[dst_let].width = (src_cd.width if src_cd and src_cd.width else 13)

    # 3. Horizontal Regional TOTAL Column (Col N+2)
    last_table_col = len(st_cols) + 1
    if has_horizontal_total:
        tot_col_idx = len(st_cols) + 2
        last_table_col = tot_col_idx
        tot_let = get_column_letter(tot_col_idx)
        last_st_let = get_column_letter(len(st_cols) + 1)
        donor_col = style_total_col if style_total_col is not None else st_cols[-1]

        # Header
        sh_tot = src_ws.cell(header_row, donor_col)
        dh_tot = dst_ws.cell(header_row, tot_col_idx, meta["total_header"])
        _copy_cell_style(sh_tot, dh_tot)

        # Daily row formulas
        ref_tot_data = src_ws.cell(first_data_row, donor_col)
        for r in range(first_data_row, last_data_row + 1):
            sc_tot = src_ws.cell(r, donor_col)
            if r in date_rows:
                row_formula = f"=B{r}" if len(st_cols) == 1 else f"=SUM(B{r}:{last_st_let}{r})"
            else:
                row_formula = None
            dc_tot = dst_ws.cell(r, tot_col_idx, row_formula)
            _copy_cell_style(sc_tot if sc_tot.has_style else ref_tot_data, dc_tot)
            if not dc_tot.number_format or dc_tot.number_format == "General":
                dc_tot.number_format = ref_tot_data.number_format or "#,##0.00"

        # Bottom TOTAL formula
        if total_row is not None:
            sc_btot = src_ws.cell(total_row, donor_col)
            dc_btot = dst_ws.cell(
                total_row,
                tot_col_idx,
                f"=SUM({tot_let}{first_data_row}:{tot_let}{last_data_row})",
            )
            _copy_cell_style(sc_btot if sc_btot.has_style else ref_tot_data, dc_btot)
            if not dc_btot.number_format or dc_btot.number_format == "General":
                dc_btot.number_format = ref_tot_data.number_format or "#,##0.00"

        donor_cd = src_ws.column_dimensions.get(get_column_letter(donor_col))
        dst_ws.column_dimensions[tot_let].width = (donor_cd.width if donor_cd and donor_cd.width else 15)

    # 4. Title & Regional Banner Rows Above Header Row
    banner_fill = PatternFill(fill_type="solid", fgColor="DCEAF7")
    bold_font = Font(bold=True)
    center_align = Alignment(horizontal="center", vertical="center")
    last_table_let = get_column_letter(last_table_col)

    if header_row >= 3:
        title_row = header_row - 2
        banner_row = header_row - 1

        t_cell = dst_ws.cell(title_row, 2, f"{sheet_name.upper()} SALES")
        t_cell.font = bold_font

        b_cell = dst_ws.cell(banner_row, 2, meta["banner"])
        b_cell.font = bold_font
        b_cell.fill = banner_fill
        b_cell.alignment = center_align
        for c in range(2, last_table_col + 1):
            dst_ws.cell(banner_row, c).fill = banner_fill
        if last_table_col >= 3:
            dst_ws.merge_cells(f"B{banner_row}:{last_table_let}{banner_row}")
    elif header_row == 2:
        t_cell = dst_ws.cell(1, 2, f"{sheet_name.upper()} SALES")
        t_cell.font = bold_font
        t_cell.fill = banner_fill

    # Freeze top header rows and Column A (DATE)
    dst_ws.freeze_panes = f"B{header_row + 1}"


def generate_regional_workbooks(
    master_wb: Workbook,
    config: SalesConfig,
) -> tuple[dict[str, Path], dict[str, dict[str, int]]]:
    """Splits the populated master sales workbook into 3 standalone regional workbooks: Ogun, Lagos, and Oyo.

    Returns:
        (regional_paths_dict, regional_station_counts_by_sheet)
        where regional_paths_dict maps 'ogun', 'lagos', 'oyo' -> saved temporary .xlsx Path.
    """
    sheet_Order_and_fallbacks = [
        (sname, (
            config.pms_header_row if sname == config.pms_sheet_name else
            config.ago_header_row if sname == config.ago_sheet_name else
            config.lpg_header_row if sname == config.lpg_sheet_name else
            config.cng_header_row
        ))
        for sname in master_wb.sheetnames
        if sname in {
            config.pms_sheet_name,
            config.ago_sheet_name,
            config.lpg_sheet_name,
            config.cng_sheet_name,
        }
    ]

    # First pass: learn station-to-region mappings from explicit regional sheets (PMS, AGO, LPG) first
    learned_station_regions: dict[str, str] = {}
    sheet_analyses: dict[str, dict[str, Any]] = {}

    # Analyze PMS/AGO/LPG first so CNG inherits any newly added station's region automatically
    ordered_for_learning = sorted(
        sheet_Order_and_fallbacks,
        key=lambda item: 1 if item[0] == config.cng_sheet_name else 0,
    )
    for sname, fb_row in ordered_for_learning:
        ws = master_wb[sname]
        h_row = detect_header_row(ws, fb_row) if config.auto_detect_layout else fb_row
        date_map = build_date_row_map(ws)
        date_rows = sorted(date_map.values())
        reg_cols, reg_sub_cols, fb_tot_col = _analyze_sheet_regions(ws, h_row, learned_station_regions)
        sheet_analyses[sname] = {
            "header_row": h_row,
            "date_rows": date_rows,
            "region_cols": reg_cols,
            "region_sub_cols": reg_sub_cols,
            "fallback_total_col": fb_tot_col,
        }

    regional_paths: dict[str, Path] = {}
    regional_counts: dict[str, dict[str, int]] = {r: {} for r in REGION_ORDER}

    for region_key in REGION_ORDER:
        reg_wb = openpyxl.Workbook()
        default_ws = reg_wb.active
        sheets_added = 0

        for sname, _ in sheet_Order_and_fallbacks:
            info = sheet_analyses[sname]
            st_cols = info["region_cols"].get(region_key, [])
            date_rows = info["date_rows"]
            if not st_cols or not date_rows:
                continue

            src_ws = master_wb[sname]
            dst_ws = reg_wb.create_sheet(title=sname)
            style_tot_col = info["region_sub_cols"].get(region_key) or info["fallback_total_col"]
            # Include horizontal TOTAL column whenever source sheet had horizontal totals (or multiple stations)
            has_horiz_total = (style_tot_col is not None) or (len(st_cols) > 1)

            _populate_regional_sheet(
                src_ws=src_ws,
                dst_ws=dst_ws,
                sheet_name=sname,
                region_key=region_key,
                header_row=info["header_row"],
                date_rows=date_rows,
                st_cols=st_cols,
                style_total_col=style_tot_col,
                has_horizontal_total=has_horiz_total,
            )
            regional_counts[region_key][sname] = len(st_cols)
            sheets_added += 1

        if sheets_added > 0:
            reg_wb.remove(default_ws)
            with tempfile.NamedTemporaryFile(
                delete=False,
                suffix=".xlsx",
                prefix=f"SALES_REPORT_{region_key.upper()}_",
            ) as reg_tmp:
                reg_path = Path(reg_tmp.name)
            reg_wb.save(reg_path)
            regional_paths[region_key] = reg_path
        reg_wb.close()

    return regional_paths, regional_counts
