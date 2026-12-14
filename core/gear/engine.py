from __future__ import annotations

from copy import deepcopy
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

from core.memory import cleanup_files, force_gc, spool_uploaded_file
from .config import GearConfig
from .extractors import (
    TankValues,
    extract_meter_sales,
    extract_station_sheet_date,
    extract_tank_data,
)
from .formulas import build_average_formula, build_total_formulas
from .layout import (
    ResolvedGearLayout,
    detect_tank_header_row_and_version,
    infer_expected_month_and_year,
    prepare_target_block_in_sheet,
    resolve_gear_layout,
    resolve_gear_worksheet,
    scan_report_blocks,
)
from .matcher import get_merged_or_cell_value, is_protected_column, match_station_columns
from .utils import decimal_to_excel, normalize_tank_name, parse_number
from .xml_preserver import preserve_gear_extensions

logger = logging.getLogger(__name__)


@dataclass
class _ExtractedStationRecord:
    filename: str
    sheet_date: date | None
    tank_rows: dict[str, TankValues]
    meter_sales: dict[str, Decimal]
    error: str | None = None


@dataclass
class GearBatchResult:
    output_path: Path | None
    processed_count: int
    skipped_count: int
    logs: list[dict[str, Any]]
    total_formulas_written: list[dict[str, str]]
    resolved_layout: ResolvedGearLayout | None = None
    regional_outputs: dict[str, Path] = field(default_factory=dict)

    def all_output_paths(self) -> dict[str, Path]:
        """Returns available output paths keyed by 'lagos', 'ogun', 'oyo', and 'overall'."""
        out: dict[str, Path] = {}
        for region_key in ("lagos", "ogun", "oyo"):
            reg_p = self.regional_outputs.get(region_key)
            if reg_p is not None:
                out[region_key] = reg_p
        if self.output_path is not None:
            out["overall"] = self.output_path
        return out


def _is_zero_tank_record(tank_values: TankValues) -> bool:
    values = (tank_values.dipping_sales, tank_values.actual_gear, tank_values.expected_gear)
    return all(v == 0 for v in values if v is not None) and any(v is not None for v in values)


def _needs_formula_fallback(
    tank_rows: dict[str, TankValues],
    meter_sales: dict[str, Decimal],
) -> bool:
    if not tank_rows or not meter_sales:
        return True
    for tv in tank_rows.values():
        if tv.joined_or_empty:
            continue
        if tv.dipping_sales is None or tv.actual_gear is None or tv.expected_gear is None:
            return True
    return False


def _last_active_header_column(sheet: Worksheet, tank_row: int) -> int:
    station_row = tank_row - 1
    max_c = sheet.max_column or 1
    for c in range(max_c, 1, -1):
        t_val = sheet.cell(tank_row, c).value
        s_val = get_merged_or_cell_value(sheet, station_row, c) if station_row >= 1 else None
        if t_val not in (None, "") or s_val not in (None, ""):
            return c
    return max_c


def _ensure_standard_conditional_formatting(
    sheet: Worksheet,
    gear_percent_row: int,
    average_gear_row: int,
    max_col_idx: int,
) -> None:
    """Ensures standard openpyxl conditional formatting covers A{pct}:{max_col}{avg} when CF rules exist."""
    if not len(sheet.conditional_formatting) or max_col_idx < 2:
        return

    max_col_let = get_column_letter(max_col_idx)
    check_end_pct = f"{max_col_let}{gear_percent_row}"
    check_end_avg = f"{max_col_let}{average_gear_row}"

    donor_rules = []
    already_covered = False
    for cf in sheet.conditional_formatting:
        if cf.rules and not donor_rules:
            donor_rules = [deepcopy(r) for r in cf.rules]
        if check_end_pct in cf.sqref and check_end_avg in cf.sqref:
            already_covered = True
            break

    if donor_rules and not already_covered:
        target_range = f"A{gear_percent_row}:{max_col_let}{average_gear_row}"
        for rule in donor_rules:
            sheet.conditional_formatting.add(target_range, rule)


def process_gear_batch(
    master_gear_file: Any,
    source_files: list[Any],
    config: GearConfig,
    dry_run: bool = False,
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> GearBatchResult:
    """Iteratively processes source workbooks against a master Gear workbook with smart v2 block detection."""
    config.validate()

    master_filename = getattr(master_gear_file, "name", None)
    if master_filename is None and isinstance(master_gear_file, (str, Path)):
        master_filename = Path(master_gear_file).name
    source_filenames = [
        getattr(f, "name", Path(f).name if isinstance(f, (str, Path)) else f"file_{i + 1}.xlsx")
        for i, f in enumerate(source_files)
    ]

    # Spool master workbook to disk
    master_path = spool_uploaded_file(master_gear_file, prefix="gear_master_")
    output_path: Path | None = None
    regional_outputs: dict[str, Path] = {}
    resolved_layout: ResolvedGearLayout | None = None
    master_wb = None

    logs: list[dict[str, Any]] = []
    processed_count = 0
    skipped_count = 0
    total_formulas: list[dict[str, str]] = []

    try:
        master_wb = openpyxl.load_workbook(master_path)
        pref_sheet = (config.gear_sheet_name or "").strip()
        if pref_sheet and pref_sheet.upper() != "SHEET1":
            ci_match = next(
                (s for s in master_wb.sheetnames if s.strip().upper() == pref_sheet.upper()),
                None,
            )
            if pref_sheet not in master_wb.sheetnames and ci_match is None:
                available = ", ".join(master_wb.sheetnames)
                raise ValueError(
                    f"Gear sheet '{config.gear_sheet_name}' not found. Available sheets: {available}"
                )
        sheet = resolve_gear_worksheet(master_wb, pref_sheet or "Sheet1")

        # Pre-infer expected month so station sheet date parsing resolves inverted dd/mm dates accurately
        pre_tank_row, _ = detect_tank_header_row_and_version(sheet)
        pre_blocks = scan_report_blocks(sheet, pre_tank_row)
        expected_month, _ = infer_expected_month_and_year(
            pre_blocks,
            master_filename=master_filename,
            source_filenames=source_filenames,
        )

        # Phase 1: Iterative low-RAM stream extraction across all station workbooks
        total_files = len(source_files)
        extracted_records: list[_ExtractedStationRecord] = []

        for idx, src_file in enumerate(source_files):
            filename = source_filenames[idx]
            if progress_callback:
                progress_callback(idx + 1, total_files, filename)

            src_path = spool_uploaded_file(src_file, prefix=f"gear_src_{idx}_")
            src_wb = None
            src_wb_formula = None
            try:
                src_wb = openpyxl.load_workbook(src_path, data_only=True)
                visible_sheets = [s for s in src_wb.worksheets if s.sheet_state != "hidden"]
                if not visible_sheets:
                    raise ValueError("Workbook has no visible worksheets.")
                try:
                    src_sheet = visible_sheets[config.source_sheet_index]
                except IndexError:
                    raise ValueError(f"Sheet index {config.source_sheet_index} out of range.")

                sheet_date = extract_station_sheet_date(
                    src_sheet,
                    filename=filename,
                    expected_month=expected_month,
                )
                tank_rows = extract_tank_data(src_sheet)
                meter_sales = extract_meter_sales(src_sheet, tank_rows)

                if _needs_formula_fallback(tank_rows, meter_sales):
                    src_wb_formula = openpyxl.load_workbook(src_path, data_only=False)
                    vis_f = [s for s in src_wb_formula.worksheets if s.sheet_state != "hidden"]
                    if vis_f:
                        f_sheet = vis_f[config.source_sheet_index]
                        tank_rows = extract_tank_data(src_sheet, formula_sheet=f_sheet)
                        meter_sales = extract_meter_sales(src_sheet, tank_rows, formula_sheet=f_sheet)
                        if sheet_date is None:
                            sheet_date = extract_station_sheet_date(
                                f_sheet,
                                filename=filename,
                                expected_month=expected_month,
                            )

                extracted_records.append(
                    _ExtractedStationRecord(
                        filename=filename,
                        sheet_date=sheet_date,
                        tank_rows=tank_rows,
                        meter_sales=meter_sales,
                    )
                )
            except Exception as exc:
                extracted_records.append(
                    _ExtractedStationRecord(
                        filename=filename,
                        sheet_date=None,
                        tank_rows={},
                        meter_sales={},
                        error=str(exc),
                    )
                )
            finally:
                if src_wb_formula:
                    try:
                        src_wb_formula.close()
                    except Exception:
                        pass
                if src_wb:
                    try:
                        src_wb.close()
                    except Exception:
                        pass
                cleanup_files(src_path)

        # Phase 2: Smart target report block & gap row auto-resolution
        extracted_dates = [r.sheet_date for r in extracted_records if r.sheet_date is not None]
        resolved_layout = resolve_gear_layout(
            sheet=sheet,
            config=config,
            extracted_station_dates=extracted_dates,
            master_filename=master_filename,
            source_filenames=source_filenames,
        )
        resolved_cfg = resolved_layout.to_gear_config(config)

        if not dry_run:
            prepare_target_block_in_sheet(sheet, resolved_layout)

        # Phase 3: Station column matching, value writes, and running formula generation
        touched_tank_cols: dict[int, Decimal | None] = {}

        for rec in extracted_records:
            filename = rec.filename
            if rec.error is not None:
                skipped_count += 1
                logs.append({
                    "file": filename,
                    "station": "-",
                    "tank": "-",
                    "meter": None,
                    "dipping": None,
                    "actual_gear": None,
                    "expected_gear": None,
                    "destination_col": "-",
                    "status": "Error",
                    "message": rec.error,
                })
                continue

            tank_rows = rec.tank_rows
            meter_sales = rec.meter_sales
            all_tanks = sorted(set(tank_rows) | set(meter_sales))

            columns, station_name, score = match_station_columns(
                sheet=sheet,
                config=resolved_cfg,
                source_filename=filename,
                source_tanks=set(all_tanks),
                header_row_for_tanks=resolved_layout.header_row_for_tanks,
                protected_last_columns_count=resolved_layout.protected_last_columns_count,
            )

            if not columns:
                skipped_count += 1
                logs.append({
                    "file": filename,
                    "station": station_name,
                    "tank": "-",
                    "meter": None,
                    "dipping": None,
                    "actual_gear": None,
                    "expected_gear": None,
                    "destination_col": "-",
                    "status": "Skipped",
                    "message": f"No matching PMS/AGO tank columns found (score={score:.2f})",
                })
                continue

            for tank in all_tanks:
                col_idx = columns.get(tank)
                tank_values = tank_rows.get(tank)
                meter_value = meter_sales.get(tank)

                if meter_value is None and tank_values and _is_zero_tank_record(tank_values):
                    meter_value = Decimal("0")

                if tank_values and tank_values.joined_or_empty:
                    logs.append({
                        "file": filename,
                        "station": station_name,
                        "tank": tank,
                        "meter": float(meter_value) if meter_value is not None else None,
                        "dipping": None,
                        "actual_gear": None,
                        "expected_gear": None,
                        "destination_col": get_column_letter(col_idx) if col_idx else "-",
                        "status": "Skipped",
                        "message": "Joined / empty tank row",
                    })
                    continue

                if col_idx is None:
                    logs.append({
                        "file": filename,
                        "station": station_name,
                        "tank": tank,
                        "meter": float(meter_value) if meter_value is not None else None,
                        "dipping": float(tank_values.dipping_sales) if tank_values and tank_values.dipping_sales is not None else None,
                        "actual_gear": float(tank_values.actual_gear) if tank_values and tank_values.actual_gear is not None else None,
                        "expected_gear": float(tank_values.expected_gear) if tank_values and tank_values.expected_gear is not None else None,
                        "destination_col": "-",
                        "status": "Skipped",
                        "message": "No matching column for tank in station block",
                    })
                    continue

                if is_protected_column(
                    sheet,
                    col_idx,
                    resolved_layout.protected_last_columns_count,
                    header_row_for_tanks=resolved_layout.header_row_for_tanks,
                ):
                    logs.append({
                        "file": filename,
                        "station": station_name,
                        "tank": tank,
                        "meter": float(meter_value) if meter_value is not None else None,
                        "dipping": None,
                        "actual_gear": None,
                        "expected_gear": None,
                        "destination_col": get_column_letter(col_idx),
                        "status": "Skipped",
                        "message": "Target column is protected",
                    })
                    continue

                exp_val = tank_values.expected_gear if tank_values else None
                writes = [
                    (resolved_layout.sales_meter_row, meter_value),
                    (resolved_layout.sales_dipping_row, tank_values.dipping_sales if tank_values else None),
                    (resolved_layout.actual_gear_row, tank_values.actual_gear if tank_values else None),
                    (resolved_layout.expected_gear_row, exp_val),
                ]

                if not dry_run:
                    for row_idx, val in writes:
                        if val is not None:
                            sheet.cell(row_idx, col_idx).value = decimal_to_excel(val)

                    col_letter = get_column_letter(col_idx)
                    if exp_val is not None and exp_val != 0:
                        sheet.cell(resolved_layout.gear_percent_row, col_idx).value = (
                            f"={col_letter}{resolved_layout.actual_gear_row}/"
                            f"{col_letter}{resolved_layout.expected_gear_row}*100"
                        )
                    else:
                        # Avoid #DIV/0! when expected gear is 0/blank so cumulative AVERAGE GEAR stays valid
                        sheet.cell(resolved_layout.gear_percent_row, col_idx).value = None

                    prev_formula = (
                        sheet.cell(resolved_layout.previous_average_gear_row, col_idx).value
                        if resolved_layout.previous_average_gear_row
                        else None
                    )
                    avg_formula = build_average_formula(
                        prev_formula if isinstance(prev_formula, str) else None,
                        col_idx,
                        resolved_layout.gear_percent_row,
                        meter_value,
                    )
                    sheet.cell(resolved_layout.average_gear_row, col_idx).value = avg_formula
                    touched_tank_cols[col_idx] = meter_value

                logs.append({
                    "file": filename,
                    "station": station_name,
                    "tank": tank,
                    "meter": float(meter_value) if meter_value is not None else None,
                    "dipping": float(tank_values.dipping_sales) if tank_values and tank_values.dipping_sales is not None else None,
                    "actual_gear": float(tank_values.actual_gear) if tank_values and tank_values.actual_gear is not None else None,
                    "expected_gear": float(exp_val) if exp_val is not None else None,
                    "destination_col": get_column_letter(col_idx),
                    "status": "Preview" if dry_run else "Written",
                    "message": f"OK (score={score:.2f})",
                })

            processed_count += 1

        if not dry_run:
            # Carry forward running AVERAGE GEAR formulas for untouched tank columns
            if resolved_layout.previous_average_gear_row is not None:
                max_c = sheet.max_column or 1
                for col_idx in range(2, max_c + 1):
                    if col_idx in touched_tank_cols:
                        continue
                    if is_protected_column(
                        sheet,
                        col_idx,
                        resolved_layout.protected_last_columns_count,
                        header_row_for_tanks=resolved_layout.header_row_for_tanks,
                    ):
                        continue
                    if not normalize_tank_name(sheet.cell(resolved_layout.header_row_for_tanks, col_idx).value):
                        continue
                    cur_avg = sheet.cell(resolved_layout.average_gear_row, col_idx).value
                    prev_avg = sheet.cell(resolved_layout.previous_average_gear_row, col_idx).value
                    if cur_avg in (None, "") and isinstance(prev_avg, str) and prev_avg.strip().startswith("="):
                        sheet.cell(resolved_layout.average_gear_row, col_idx).value = build_average_formula(
                            prev_avg,
                            col_idx,
                            resolved_layout.gear_percent_row,
                            Decimal("0"),
                        )

            # Build regional subtotal & overall total formulas on target block
            total_formulas = build_total_formulas(
                sheet,
                resolved_cfg,
                prior_gear_percent_rows=resolved_layout.prior_gear_percent_rows,
            )

            # Cascade-refresh subsequent blocks if an earlier block was updated in-place mid-month
            if resolved_layout.is_in_place_update and resolved_layout.subsequent_blocks:
                running_prev_avg_row = resolved_layout.average_gear_row
                running_prior_pcts = list(resolved_layout.prior_gear_percent_rows) + [
                    resolved_layout.gear_percent_row
                ]
                for sub_blk in resolved_layout.subsequent_blocks:
                    for col_idx in touched_tank_cols:
                        prev_f = sheet.cell(running_prev_avg_row, col_idx).value
                        sub_meter = parse_number(sheet.cell(sub_blk.sales_meter_row, col_idx).value)
                        sheet.cell(sub_blk.average_gear_row, col_idx).value = build_average_formula(
                            prev_f if isinstance(prev_f, str) else None,
                            col_idx,
                            sub_blk.gear_percent_row,
                            sub_meter,
                        )
                    sub_cfg = GearConfig(
                        gear_sheet_name=sheet.title,
                        header_row_for_tanks=resolved_layout.header_row_for_tanks,
                        sales_meter_row=sub_blk.sales_meter_row,
                        sales_dipping_row=sub_blk.sales_dipping_row,
                        actual_gear_row=sub_blk.actual_gear_row,
                        expected_gear_row=sub_blk.expected_gear_row,
                        gear_percent_row=sub_blk.gear_percent_row,
                        average_gear_row=sub_blk.average_gear_row,
                        previous_average_gear_row=running_prev_avg_row,
                        protected_last_columns_count=resolved_layout.protected_last_columns_count,
                    )
                    build_total_formulas(sheet, sub_cfg, prior_gear_percent_rows=running_prior_pcts)
                    running_prev_avg_row = sub_blk.average_gear_row
                    running_prior_pcts.append(sub_blk.gear_percent_row)

            # Ensure standard conditional formatting rules cover target rows up to the last active column
            last_active_col = _last_active_header_column(sheet, resolved_layout.header_row_for_tanks)
            _ensure_standard_conditional_formatting(
                sheet,
                resolved_layout.gear_percent_row,
                resolved_layout.average_gear_row,
                last_active_col,
            )

            # Optional 4-report regional output splitting (ONLY when config.split_by_region is True)
            if config.split_by_region:
                from .regional_splitter import generate_regional_gear_workbooks

                regional_outputs = generate_regional_gear_workbooks(
                    src_ws=sheet,
                    layout=resolved_layout,
                )

            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx", prefix="GEAR_FILLED_") as out_tmp:
                output_path = Path(out_tmp.name)
            master_wb.save(output_path)
            master_wb.close()
            master_wb = None

            donor_pct_row = (
                resolved_layout.donor_block_start_row + 4
                if resolved_layout.donor_block_start_row is not None
                else None
            )
            donor_avg_row = (
                resolved_layout.donor_block_start_row + 5
                if resolved_layout.donor_block_start_row is not None
                else None
            )
            max_col_let = get_column_letter(last_active_col) if last_active_col >= 2 else None

            # Restore enhanced x14 conditional formatting (if present in source master XML)
            preserve_gear_extensions(
                source_master_path=master_path,
                generated_output_path=output_path,
                gear_sheet_name=resolved_layout.sheet_name,
                gear_percent_row=resolved_layout.gear_percent_row,
                average_gear_row=resolved_layout.average_gear_row,
                donor_gear_percent_row=donor_pct_row,
                donor_average_gear_row=donor_avg_row,
                max_col_letter=max_col_let,
            )

    finally:
        if master_wb:
            try:
                master_wb.close()
            except Exception:
                pass
        cleanup_files(master_path)
        force_gc()

    return GearBatchResult(
        output_path=output_path,
        processed_count=processed_count,
        skipped_count=skipped_count,
        logs=logs,
        total_formulas_written=total_formulas,
        resolved_layout=resolved_layout,
        regional_outputs=regional_outputs,
    )
