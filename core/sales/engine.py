from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
import logging
from pathlib import Path
import tempfile
from typing import Any, Callable

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from core.gear.utils import decimal_to_excel
from core.memory import cleanup_files, force_gc, spool_uploaded_file
from .config import SalesConfig
from .extractors import _sheet_needs_formula_fallback, extract_station_sales_records
from .matcher import (
    build_date_row_map,
    build_station_column_map,
    detect_header_row,
    detect_template_version,
    is_same_canonical_station,
    is_subtotal_or_meta_header,
    match_cng_station_column,
    match_station_column,
)
from .regional_splitter import generate_regional_workbooks

logger = logging.getLogger(__name__)


@dataclass
class SalesBatchResult:
    output_path: Path | None
    processed_count: int
    skipped_count: int
    total_records_written: int
    logs: list[dict[str, Any]]
    summary_metrics: dict[str, Any]
    regional_outputs: dict[str, Path] = field(default_factory=dict)

    def all_output_paths(self) -> dict[str, Path]:
        """Returns all generated report paths keyed by 'ogun', 'lagos', 'oyo', and 'overall'."""
        paths = dict(self.regional_outputs)
        if self.output_path is not None:
            paths["overall"] = self.output_path
        return paths


def _find_total_row(ws: Worksheet, after_row: int) -> int | None:
    max_r = ws.max_row or (after_row + 5)
    for r in range(after_row + 1, min(max_r + 1, after_row + 10)):
        if str(ws.cell(r, 1).value or "").strip().upper() == "TOTAL":
            return r
    return None


def repair_v2_sheet_formulas(
    ws: Worksheet,
    header_row: int,
    date_rows: list[int],
    dry_run: bool = False,
) -> int:
    """Normalizes and repairs regional subtotals, overall totals, and bottom column SUM formulas on a v2 sheet.

    Fixes:
      - Shifted '=SUM(...)' formulas accidentally placed in blank spacer columns or unfilled station columns
      - Missing or broken ('#REF!') regional subtotal formulas across all calendar rows
      - Over-broad regional subtotal ranges (such as LPG Oyo Z column summing B:Y instead of R:Y)
      - Missing or truncated bottom TOTAL row '=SUM(col_start:col_end)' ranges
    """
    if not date_rows:
        return 0

    sorted_rows = sorted(date_rows)
    first_data_row = sorted_rows[0]
    last_data_row = sorted_rows[-1]
    total_row = _find_total_row(ws, last_data_row)

    max_c = ws.max_column or 75
    last_hdr_col = 1
    for c in range(2, max_c + 1):
        val = ws.cell(header_row, c).value
        if val is not None and str(val).strip() != "":
            last_hdr_col = c

    if last_hdr_col < 2:
        return 0

    spacer_cols: list[int] = []
    all_station_cols: list[int] = []
    current_region_stations: list[int] = []
    regional_subtotals: list[tuple[int, list[int]]] = []
    overall_total_col: int | None = None

    for c in range(2, last_hdr_col + 1):
        raw_hdr = ws.cell(header_row, c).value
        hdr = str(raw_hdr).strip() if raw_hdr is not None else ""
        upper_hdr = hdr.upper()

        if not hdr:
            spacer_cols.append(c)
        elif "TOTAL" in upper_hdr or upper_hdr == "OVERALL":
            if current_region_stations:
                regional_subtotals.append((c, list(current_region_stations)))
                current_region_stations = []
            elif regional_subtotals and overall_total_col is None:
                overall_total_col = c
        elif not is_subtotal_or_meta_header(hdr):
            all_station_cols.append(c)
            current_region_stations.append(c)

    repaired_count = 0

    def _apply_formula(r: int, c: int, expected: str | None, ref_num_fmt: str | None = None) -> None:
        nonlocal repaired_count
        cell = ws.cell(r, c)
        curr = cell.value
        if expected is None:
            if isinstance(curr, str) and curr.strip().startswith("="):
                repaired_count += 1
                if not dry_run:
                    cell.value = None
        else:
            curr_norm = curr.strip().upper() if isinstance(curr, str) else curr
            if curr_norm != expected.upper():
                repaired_count += 1
                if not dry_run:
                    cell.value = expected
                    if ref_num_fmt and ref_num_fmt != "General" and (not cell.number_format or cell.number_format == "General"):
                        cell.number_format = ref_num_fmt

    # 1. Clear stray shifted formulas from blank spacer columns
    for c in spacer_cols:
        for r in sorted_rows:
            _apply_formula(r, c, None)
        if total_row is not None:
            _apply_formula(total_row, c, None)

    # 2. Clear stray shifted '=SUM(...)' formulas from unfilled station cells & repair station TOTAL row
    for c in all_station_cols:
        col_let = get_column_letter(c)
        ref_fmt = ws.cell(first_data_row, c).number_format
        for r in sorted_rows:
            val = ws.cell(r, c).value
            if isinstance(val, str) and val.strip().startswith("="):
                _apply_formula(r, c, None)
        if total_row is not None:
            expected_tot = f"=SUM({col_let}{first_data_row}:{col_let}{last_data_row})"
            _apply_formula(total_row, c, expected_tot, ref_num_fmt=ref_fmt)

    # 3. Repair Regional Subtotal Columns across all calendar rows and bottom TOTAL row
    for sub_col, st_cols in regional_subtotals:
        sub_let = get_column_letter(sub_col)
        first_let = get_column_letter(st_cols[0])
        last_let = get_column_letter(st_cols[-1])
        ref_fmt = ws.cell(first_data_row, sub_col).number_format

        for r in sorted_rows:
            if len(st_cols) == 1:
                expected_row = f"={first_let}{r}"
            else:
                expected_row = f"=SUM({first_let}{r}:{last_let}{r})"
            _apply_formula(r, sub_col, expected_row, ref_num_fmt=ref_fmt)

        if total_row is not None:
            expected_tot = f"=SUM({sub_let}{first_data_row}:{sub_let}{last_data_row})"
            _apply_formula(total_row, sub_col, expected_tot, ref_num_fmt=ref_fmt)

    # 4. Repair Overall TOTAL Column across all calendar rows and bottom TOTAL row
    if overall_total_col is not None and regional_subtotals:
        ov_let = get_column_letter(overall_total_col)
        reg_letters = [get_column_letter(rc) for rc, _ in regional_subtotals]
        ref_fmt = ws.cell(first_data_row, overall_total_col).number_format

        for r in sorted_rows:
            expected_row = "=" + "+".join(f"{rl}{r}" for rl in reg_letters)
            _apply_formula(r, overall_total_col, expected_row, ref_num_fmt=ref_fmt)

        if total_row is not None:
            expected_tot = f"=SUM({ov_let}{first_data_row}:{ov_let}{last_data_row})"
            _apply_formula(total_row, overall_total_col, expected_tot, ref_num_fmt=ref_fmt)

    return repaired_count


def _extract_records_with_fallback(
    src_path: Path,
    filename: str,
    config: SalesConfig,
    expected_month: int | None,
) -> list[Any]:
    """Loads a station workbook with data_only=True and lazily opens data_only=False if formulas are uncached."""
    src_wb = None
    formula_wb = None
    try:
        src_wb = openpyxl.load_workbook(src_path, data_only=True)
        needs_formula = any(
            _sheet_needs_formula_fallback(ws)
            for ws in src_wb.worksheets
            if ws.sheet_state != "hidden"
        )
        if needs_formula:
            formula_wb = openpyxl.load_workbook(src_path, data_only=False)

        return extract_station_sales_records(
            src_wb,
            filename,
            config,
            expected_month=expected_month,
            formula_workbook=formula_wb,
        )
    finally:
        if formula_wb is not None:
            try:
                formula_wb.close()
            except Exception:
                pass
        if src_wb is not None:
            try:
                src_wb.close()
            except Exception:
                pass


def process_sales_batch(
    master_sales_file: Any,
    source_files: list[Any] | None = None,
    config: SalesConfig | None = None,
    dry_run: bool = False,
    progress_callback: Callable[[int, int, str], None] | None = None,
    cng_files: list[Any] | None = None,
) -> SalesBatchResult:
    """Iteratively processes daily station & CNG workbooks and aggregates sales into master sales report."""
    if config is None:
        config = SalesConfig()
    config.validate()

    station_inputs = list(source_files or [])
    cng_inputs = list(cng_files or [])

    master_path = spool_uploaded_file(master_sales_file, prefix="sales_master_")
    output_path: Path | None = None
    regional_outputs: dict[str, Path] = {}
    regional_station_counts: dict[str, dict[str, int]] = {}
    master_wb = None

    logs: list[dict[str, Any]] = []
    processed_count = 0
    skipped_count = 0
    total_records_written = 0
    repaired_formulas_count = 0
    template_version = "v1"

    total_pms_litres = Decimal("0")
    total_ago_litres = Decimal("0")
    total_lpg_kg = Decimal("0")
    total_cng_scm = Decimal("0")

    try:
        master_wb = openpyxl.load_workbook(master_path, data_only=False)

        # Validate required PMS & AGO master sheets
        for sheet_name in (config.pms_sheet_name, config.ago_sheet_name):
            if sheet_name not in master_wb.sheetnames:
                available = ", ".join(master_wb.sheetnames)
                raise ValueError(
                    f"Required sheet '{sheet_name}' not found in master workbook. Available sheets: {available}"
                )

        template_version = detect_template_version(master_wb, config)

        pms_ws = master_wb[config.pms_sheet_name]
        ago_ws = master_wb[config.ago_sheet_name]
        lpg_ws = master_wb[config.lpg_sheet_name] if config.lpg_sheet_name in master_wb.sheetnames else None
        cng_ws = master_wb[config.cng_sheet_name] if config.cng_sheet_name in master_wb.sheetnames else None

        # Resolve header rows (auto-detects Row 2/3 in v1 vs Row 3/4/2 in v2)
        pms_h_row = detect_header_row(pms_ws, config.pms_header_row) if config.auto_detect_layout else config.pms_header_row
        ago_h_row = detect_header_row(ago_ws, config.ago_header_row) if config.auto_detect_layout else config.ago_header_row
        lpg_h_row = (
            (detect_header_row(lpg_ws, config.lpg_header_row) if config.auto_detect_layout else config.lpg_header_row)
            if lpg_ws is not None
            else config.lpg_header_row
        )
        cng_h_row = (
            (detect_header_row(cng_ws, config.cng_header_row) if config.auto_detect_layout else config.cng_header_row)
            if cng_ws is not None
            else config.cng_header_row
        )

        # Build column maps for stations (automatically excludes '* TOTAL' regional subtotals)
        pms_cols = build_station_column_map(pms_ws, pms_h_row)
        ago_cols = build_station_column_map(ago_ws, ago_h_row)
        lpg_cols = build_station_column_map(lpg_ws, lpg_h_row) if lpg_ws is not None else {}
        cng_cols = build_station_column_map(cng_ws, cng_h_row) if cng_ws is not None else {}

        # Build date to row lookup maps
        pms_dates = build_date_row_map(pms_ws)
        ago_dates = build_date_row_map(ago_ws)
        lpg_dates = build_date_row_map(lpg_ws) if lpg_ws is not None else {}
        cng_dates = build_date_row_map(cng_ws) if cng_ws is not None else {}

        # Determine expected month from target_date or master sheet dates
        expected_month: int | None = None
        if config.target_date:
            expected_month = config.target_date.month
        elif pms_dates:
            expected_month = next(iter(pms_dates.keys())).month
        elif ago_dates:
            expected_month = next(iter(ago_dates.keys())).month
        elif cng_dates:
            expected_month = next(iter(cng_dates.keys())).month

        total_files = len(station_inputs) + len(cng_inputs)
        step_counter = 0

        # ------------------------------------------------------------------
        # PASS 1: REGULAR STATION WORKBOOKS (PMS, AGO, LPG)
        # ------------------------------------------------------------------
        for idx, src_file in enumerate(station_inputs):
            step_counter += 1
            filename = getattr(src_file, "name", f"station_{idx + 1}.xlsx")
            if progress_callback:
                progress_callback(step_counter, total_files, filename)

            src_path = spool_uploaded_file(src_file, prefix=f"sales_src_{idx}_")
            try:
                records = _extract_records_with_fallback(
                    src_path=src_path,
                    filename=filename,
                    config=config,
                    expected_month=expected_month,
                )

                if not records:
                    skipped_count += 1
                    logs.append({
                        "file": filename,
                        "station": "-",
                        "date": "-",
                        "sheet": "-",
                        "pms_sales": None,
                        "ago_sales": None,
                        "lpg_sales": None,
                        "cng_sales": None,
                        "target_cols": "-",
                        "status": "Skipped",
                        "message": "No valid daily sales records found in workbook",
                    })
                    continue

                # If a pure CNG workbook was accidentally uploaded in the regular station batch, route it to CNG
                is_pure_cng = all(
                    r.pms is None and r.ago is None and r.lpg is None and r.cng is not None
                    for r in records
                )
                if is_pure_cng and cng_ws is not None:
                    cng_col, cng_station, cng_score = match_cng_station_column(
                        filename, cng_cols, config.match_threshold, cng_workbook_path=src_path
                    )
                    if cng_col is not None:
                        for rec in records:
                            actual_date = rec.date
                            if actual_date not in cng_dates and 1 <= actual_date.day <= 12 and 1 <= actual_date.month <= 12:
                                try:
                                    swapped = date(actual_date.year, actual_date.day, actual_date.month)
                                    if swapped in cng_dates:
                                        actual_date = swapped
                                except ValueError:
                                    pass
                            date_str = actual_date.strftime("%Y-%m-%d")
                            target_cols_desc = []
                            if rec.cng is not None:
                                total_cng_scm += rec.cng
                                row_idx = cng_dates.get(actual_date)
                                if row_idx is not None:
                                    if not dry_run:
                                        cng_ws.cell(row_idx, cng_col).value = decimal_to_excel(rec.cng)
                                    total_records_written += 1
                                    target_cols_desc.append(f"CNG:{get_column_letter(cng_col)}{row_idx}")
                            logs.append({
                                "file": filename,
                                "station": cng_station,
                                "date": date_str,
                                "sheet": rec.sheet_name,
                                "pms_sales": None,
                                "ago_sales": None,
                                "lpg_sales": None,
                                "cng_sales": float(rec.cng) if rec.cng is not None else None,
                                "target_cols": ", ".join(target_cols_desc) if target_cols_desc else "-",
                                "status": "Preview" if dry_run else "Written",
                                "message": f"CNG workbook auto-routed to '{config.cng_sheet_name}' (score={cng_score:.2f})",
                            })
                        processed_count += 1
                        continue

                # Match station columns across PMS, AGO, LPG
                pms_col, pms_station, pms_score = match_station_column(filename, pms_cols, config.match_threshold)
                ago_col, ago_station, ago_score = match_station_column(filename, ago_cols, config.match_threshold)
                lpg_col, lpg_station, lpg_score = match_station_column(filename, lpg_cols, config.match_threshold)

                # Prevent subset false-positives on LPG (e.g. Ijebu 1 -> IJEGUN 1, Alegi -> AGEGE)
                primary_station = pms_station if pms_col is not None else (ago_station if ago_col is not None else None)
                if primary_station and lpg_col is not None:
                    if not is_same_canonical_station(primary_station, lpg_station):
                        lpg_col = None
                        lpg_score = 0.0

                matched_station_name = pms_station if pms_col else (ago_station if ago_col else lpg_station)

                if pms_col is None and ago_col is None and lpg_col is None:
                    skipped_count += 1
                    logs.append({
                        "file": filename,
                        "station": matched_station_name,
                        "date": "-",
                        "sheet": "-",
                        "pms_sales": None,
                        "ago_sales": None,
                        "lpg_sales": None,
                        "cng_sales": None,
                        "target_cols": "-",
                        "status": "Skipped",
                        "message": f"Could not match station to PMS/AGO/LPG columns (score={max(pms_score, ago_score):.2f})",
                    })
                    continue

                for rec in records:
                    notes: list[str] = []
                    actual_date = rec.date
                    if actual_date not in pms_dates and 1 <= actual_date.day <= 12 and 1 <= actual_date.month <= 12:
                        try:
                            swapped = date(actual_date.year, actual_date.day, actual_date.month)
                            if swapped in pms_dates or swapped in ago_dates or swapped in lpg_dates:
                                actual_date = swapped
                                notes.append(f"Inverted date {rec.date} auto-corrected to {swapped}")
                        except ValueError:
                            pass

                    date_str = actual_date.strftime("%Y-%m-%d")
                    target_cols_desc: list[str] = []
                    status_desc = "Preview" if dry_run else "Written"

                    # 1. PMS Sales Write
                    if rec.pms is not None:
                        total_pms_litres += rec.pms
                        if pms_col is not None:
                            row_idx = pms_dates.get(actual_date)
                            if row_idx is not None:
                                if not dry_run:
                                    pms_ws.cell(row_idx, pms_col).value = decimal_to_excel(rec.pms)
                                total_records_written += 1
                                target_cols_desc.append(f"PMS:{get_column_letter(pms_col)}{row_idx}")
                            else:
                                notes.append(f"PMS date {date_str} not in master rows")
                        else:
                            notes.append("No PMS column matched")

                    # 2. AGO Sales Write
                    if rec.ago is not None:
                        total_ago_litres += rec.ago
                        if ago_col is not None:
                            row_idx = ago_dates.get(actual_date)
                            if row_idx is not None:
                                if not dry_run:
                                    ago_ws.cell(row_idx, ago_col).value = decimal_to_excel(rec.ago)
                                total_records_written += 1
                                target_cols_desc.append(f"AGO:{get_column_letter(ago_col)}{row_idx}")
                            else:
                                notes.append(f"AGO date {date_str} not in master rows")
                        else:
                            notes.append("No AGO column matched")

                    # 3. LPG Sales Write
                    if rec.lpg is not None:
                        total_lpg_kg += rec.lpg
                        if lpg_col is not None and lpg_ws is not None:
                            row_idx = lpg_dates.get(actual_date)
                            if row_idx is not None:
                                if not dry_run:
                                    lpg_ws.cell(row_idx, lpg_col).value = decimal_to_excel(rec.lpg)
                                total_records_written += 1
                                target_cols_desc.append(f"LPG:{get_column_letter(lpg_col)}{row_idx}")
                            else:
                                notes.append(f"LPG date {date_str} not in master rows")
                        else:
                            notes.append("No LPG column matched")

                    msg = "; ".join(notes) if notes else f"Matched (score={max(pms_score, ago_score, lpg_score):.2f})"
                    logs.append({
                        "file": filename,
                        "station": matched_station_name,
                        "date": date_str,
                        "sheet": rec.sheet_name,
                        "pms_sales": float(rec.pms) if rec.pms is not None else None,
                        "ago_sales": float(rec.ago) if rec.ago is not None else None,
                        "lpg_sales": float(rec.lpg) if rec.lpg is not None else None,
                        "cng_sales": None,
                        "target_cols": ", ".join(target_cols_desc) if target_cols_desc else "-",
                        "status": status_desc,
                        "message": msg,
                    })

                processed_count += 1

            except Exception as exc:
                skipped_count += 1
                logger.exception("Error processing file %s", filename)
                logs.append({
                    "file": filename,
                    "station": "-",
                    "date": "-",
                    "sheet": "-",
                    "pms_sales": None,
                    "ago_sales": None,
                    "lpg_sales": None,
                    "cng_sales": None,
                    "target_cols": "-",
                    "status": "Error",
                    "message": str(exc),
                })
            finally:
                cleanup_files(src_path)

        # ------------------------------------------------------------------
        # PASS 2: DEDICATED CNG WORKBOOK(S) (CNG ONLY)
        # ------------------------------------------------------------------
        for idx, cng_file in enumerate(cng_inputs):
            step_counter += 1
            filename = getattr(cng_file, "name", f"cng_station_{idx + 1}.xlsx")
            if progress_callback:
                progress_callback(step_counter, total_files, filename)

            if cng_ws is None:
                skipped_count += 1
                logs.append({
                    "file": filename,
                    "station": "-",
                    "date": "-",
                    "sheet": "-",
                    "pms_sales": None,
                    "ago_sales": None,
                    "lpg_sales": None,
                    "cng_sales": None,
                    "target_cols": "-",
                    "status": "Skipped",
                    "message": f"Master workbook does not contain a '{config.cng_sheet_name}' worksheet (v1 template)",
                })
                continue

            cng_path = spool_uploaded_file(cng_file, prefix=f"sales_cng_{idx}_")
            try:
                records = _extract_records_with_fallback(
                    src_path=cng_path,
                    filename=filename,
                    config=config,
                    expected_month=expected_month,
                )

                cng_records = [r for r in records if r.cng is not None]
                if not cng_records:
                    skipped_count += 1
                    logs.append({
                        "file": filename,
                        "station": "-",
                        "date": "-",
                        "sheet": "-",
                        "pms_sales": None,
                        "ago_sales": None,
                        "lpg_sales": None,
                        "cng_sales": None,
                        "target_cols": "-",
                        "status": "Skipped",
                        "message": "No valid daily CNG / CNG SCM sales records found in workbook",
                    })
                    continue

                cng_col, cng_station, cng_score = match_cng_station_column(
                    filename, cng_cols, config.match_threshold, cng_workbook_path=cng_path
                )
                if cng_col is None:
                    skipped_count += 1
                    logs.append({
                        "file": filename,
                        "station": cng_station,
                        "date": "-",
                        "sheet": "-",
                        "pms_sales": None,
                        "ago_sales": None,
                        "lpg_sales": None,
                        "cng_sales": None,
                        "target_cols": "-",
                        "status": "Skipped",
                        "message": f"Could not match CNG workbook to '{config.cng_sheet_name}' columns (score={cng_score:.2f})",
                    })
                    continue

                for rec in cng_records:
                    notes = []
                    actual_date = rec.date
                    if actual_date not in cng_dates and 1 <= actual_date.day <= 12 and 1 <= actual_date.month <= 12:
                        try:
                            swapped = date(actual_date.year, actual_date.day, actual_date.month)
                            if swapped in cng_dates:
                                actual_date = swapped
                                notes.append(f"Inverted date {rec.date} auto-corrected to {swapped}")
                        except ValueError:
                            pass

                    date_str = actual_date.strftime("%Y-%m-%d")
                    target_cols_desc = []
                    status_desc = "Preview" if dry_run else "Written"

                    if rec.cng is not None:
                        total_cng_scm += rec.cng
                        row_idx = cng_dates.get(actual_date)
                        if row_idx is not None:
                            if not dry_run:
                                cng_ws.cell(row_idx, cng_col).value = decimal_to_excel(rec.cng)
                            total_records_written += 1
                            target_cols_desc.append(f"CNG:{get_column_letter(cng_col)}{row_idx}")
                        else:
                            notes.append(f"CNG date {date_str} not in master rows")

                    msg = "; ".join(notes) if notes else f"CNG Matched (score={cng_score:.2f})"
                    logs.append({
                        "file": filename,
                        "station": cng_station,
                        "date": date_str,
                        "sheet": rec.sheet_name,
                        "pms_sales": None,
                        "ago_sales": None,
                        "lpg_sales": None,
                        "cng_sales": float(rec.cng) if rec.cng is not None else None,
                        "target_cols": ", ".join(target_cols_desc) if target_cols_desc else "-",
                        "status": status_desc,
                        "message": msg,
                    })

                processed_count += 1

            except Exception as exc:
                skipped_count += 1
                logger.exception("Error processing CNG file %s", filename)
                logs.append({
                    "file": filename,
                    "station": "-",
                    "date": "-",
                    "sheet": "-",
                    "pms_sales": None,
                    "ago_sales": None,
                    "lpg_sales": None,
                    "cng_sales": None,
                    "target_cols": "-",
                    "status": "Error",
                    "message": str(exc),
                })
            finally:
                cleanup_files(cng_path)

        # ------------------------------------------------------------------
        # PASS 3: AUTO-REPAIR V2 REGIONAL & TOTAL FORMULAS
        # ------------------------------------------------------------------
        if template_version == "v2" and config.auto_repair_formulas:
            repaired_formulas_count += repair_v2_sheet_formulas(
                pms_ws, pms_h_row, list(pms_dates.values()), dry_run=dry_run
            )
            repaired_formulas_count += repair_v2_sheet_formulas(
                ago_ws, ago_h_row, list(ago_dates.values()), dry_run=dry_run
            )
            if lpg_ws is not None and lpg_dates:
                repaired_formulas_count += repair_v2_sheet_formulas(
                    lpg_ws, lpg_h_row, list(lpg_dates.values()), dry_run=dry_run
                )
            if cng_ws is not None and cng_dates:
                repaired_formulas_count += repair_v2_sheet_formulas(
                    cng_ws, cng_h_row, list(cng_dates.values()), dry_run=dry_run
                )

        if not dry_run:
            # Generate the 3 split regional workbooks (Ogun, Lagos, Oyo) alongside the Overall output
            regional_outputs, regional_station_counts = generate_regional_workbooks(master_wb, config)

            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx", prefix="SALES_REPORT_OVERALL_") as out_tmp:
                output_path = Path(out_tmp.name)
            master_wb.save(output_path)
            master_wb.close()
            master_wb = None

    finally:
        if master_wb:
            try:
                master_wb.close()
            except Exception:
                pass
        cleanup_files(master_path)
        force_gc()

    return SalesBatchResult(
        output_path=output_path,
        processed_count=processed_count,
        skipped_count=skipped_count,
        total_records_written=total_records_written,
        logs=logs,
        summary_metrics={
            "template_version": template_version,
            "total_pms_litres": float(total_pms_litres),
            "total_ago_litres": float(total_ago_litres),
            "total_lpg_kg": float(total_lpg_kg),
            "total_cng_scm": float(total_cng_scm),
            "repaired_formulas_count": repaired_formulas_count,
            "regional_station_counts": regional_station_counts,
            "detected_header_rows": {
                "PMS": pms_h_row if "pms_h_row" in locals() else config.pms_header_row,
                "AGO": ago_h_row if "ago_h_row" in locals() else config.ago_header_row,
                "LPG": lpg_h_row if "lpg_h_row" in locals() else config.lpg_header_row,
                "CNG": cng_h_row if "cng_h_row" in locals() else config.cng_header_row,
            },
        },
        regional_outputs=regional_outputs,
    )
