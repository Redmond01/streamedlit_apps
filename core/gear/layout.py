from __future__ import annotations

import calendar
from collections import Counter
from copy import copy
from dataclasses import dataclass, field
from datetime import date, timedelta
from decimal import Decimal
import re
from typing import Any

from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from core.sales.extractors import MONTH_NAME_TO_INT, _parse_date_str
from .config import GearConfig
from .matcher import get_merged_or_cell_value, is_protected_column, is_subtotal_or_meta_station
from .utils import normalize_header, normalize_tank_name


AVG_FORMULA_DETECT_RE = re.compile(r"^=\(\s*\$?[A-Z]{1,3}\$?\d+(?:\s*\+\s*\$?[A-Z]{1,3}\$?\d+)*\s*\)\s*/\s*\d+")
GEAR_LABEL_PAREN_RE = re.compile(r"\(([^)]+)\)")
MONTH_DAY_TEXT_RE = re.compile(
    r"\b(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER|"
    r"JAN|FEB|MAR|APR|JUN|JUL|AUG|SEP|SEPT|OCT|NOV|DEC)\.?\s*(\d{1,2})\b",
    re.IGNORECASE,
)
DAY_MONTH_TEXT_RE = re.compile(
    r"\b(\d{1,2})(?:ST|ND|RD|TH)?\s+"
    r"(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER|"
    r"JAN|FEB|MAR|APR|JUN|JUL|AUG|SEP|SEPT|OCT|NOV|DEC)\b",
    re.IGNORECASE,
)

DEFAULT_TANK_NUM_FMT = '_(* #,##0.0_);_(* \\(#,##0.0\\);_(* "-"??_);_(@_)'
DEFAULT_TOTAL_NUM_FMT = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'


@dataclass(frozen=True)
class ReportBlockInfo:
    sales_meter_row: int
    sales_dipping_row: int
    actual_gear_row: int
    expected_gear_row: int
    gear_percent_row: int
    average_gear_row: int
    month_day: tuple[int, int] | None
    date_label_raw: str | None
    is_populated: bool


@dataclass(frozen=True)
class ResolvedGearLayout:
    sheet_name: str
    template_version: str
    header_row_for_tanks: int
    sales_meter_row: int
    sales_dipping_row: int
    actual_gear_row: int
    expected_gear_row: int
    gear_percent_row: int
    average_gear_row: int
    previous_average_gear_row: int | None
    protected_last_columns_count: int
    report_date: date | None
    report_date_label: str | None
    is_in_place_update: bool
    gap_rows: int
    donor_block_start_row: int | None
    prior_gear_percent_rows: list[int] = field(default_factory=list)
    subsequent_blocks: list[ReportBlockInfo] = field(default_factory=list)

    def to_gear_config(self, base_config: GearConfig) -> GearConfig:
        return GearConfig(
            gear_sheet_name=self.sheet_name,
            header_row_for_tanks=self.header_row_for_tanks,
            sales_meter_row=self.sales_meter_row,
            sales_dipping_row=self.sales_dipping_row,
            actual_gear_row=self.actual_gear_row,
            expected_gear_row=self.expected_gear_row,
            gear_percent_row=self.gear_percent_row,
            average_gear_row=self.average_gear_row,
            previous_average_gear_row=self.previous_average_gear_row,
            protected_last_columns_count=self.protected_last_columns_count,
            source_sheet_index=base_config.source_sheet_index,
            split_by_region=base_config.split_by_region,
        )


def format_short_date_label(d: date) -> str:
    """Formats a date as 'Dec 13', 'Jan 1', etc."""
    return f"{calendar.month_abbr[d.month]} {d.day}"


def parse_gear_label_month_day(label_text: Any) -> tuple[tuple[int, int] | None, str | None]:
    """Extracts (month, day) and inner label text from a Column A label such as 'GEAR % (Dec 12)'."""
    if label_text is None:
        return None, None
    text = str(label_text).strip()
    if not text:
        return None, None

    paren_match = GEAR_LABEL_PAREN_RE.search(text)
    candidate = paren_match.group(1).strip() if paren_match else text

    m1 = MONTH_DAY_TEXT_RE.search(candidate)
    if m1:
        m_num = MONTH_NAME_TO_INT.get(m1.group(1).upper())
        day_num = int(m1.group(2))
        if m_num and 1 <= day_num <= 31:
            return (m_num, day_num), candidate

    m2 = DAY_MONTH_TEXT_RE.search(candidate)
    if m2:
        day_num = int(m2.group(1))
        m_num = MONTH_NAME_TO_INT.get(m2.group(2).upper())
        if m_num and 1 <= day_num <= 31:
            return (m_num, day_num), candidate

    parsed_d = _parse_date_str(candidate)
    if parsed_d:
        return (parsed_d.month, parsed_d.day), candidate

    return None, (candidate if paren_match else None)


def resolve_gear_worksheet(wb: Workbook, preferred_name: str = "Sheet1") -> Worksheet:
    """Selects the target Gear worksheet by preferred name or auto-discovers the active Gear sheet."""
    clean_pref = (preferred_name or "").strip()
    if clean_pref and clean_pref in wb.sheetnames:
        return wb[clean_pref]

    if clean_pref:
        for sname in wb.sheetnames:
            if sname.strip().upper() == clean_pref.upper():
                return wb[sname]

    visible_sheets = [ws for ws in wb.worksheets if ws.sheet_state != "hidden"] or list(wb.worksheets)
    for ws in visible_sheets:
        for r in range(1, min((ws.max_row or 10) + 1, 12)):
            col_a = normalize_header(ws.cell(r, 1).value)
            if col_a in {"TANKS", "TANK", "STATIONS", "SALES (METER)"}:
                return ws

    return visible_sheets[0]


def detect_tank_header_row_and_version(sheet: Worksheet) -> tuple[int, str]:
    """Auto-detects the tank header row (Row 3 in v2, Row 2 in v1) and template version ('v2' vs 'v1')."""
    max_r = min(sheet.max_row or 10, 10)
    max_c = min(sheet.max_column or 300, 300)

    tank_row: int | None = None
    for r in range(1, max_r + 1):
        col_a = normalize_header(sheet.cell(r, 1).value)
        if col_a in {"TANKS", "TANK"}:
            tank_row = r
            break

    if tank_row is None:
        best_r = 2
        best_count = 0
        for r in range(1, min(max_r + 1, 7)):
            cnt = 0
            for c in range(2, max_c + 1):
                raw = sheet.cell(r, c).value
                if raw is not None and re.search(r"\b(PMS|AGO)\s*\d+\b", str(raw).upper().replace("AG0", "AGO")):
                    cnt += 1
            if cnt > best_count:
                best_count = cnt
                best_r = r
        tank_row = best_r

    # Detect v2 vs v1
    version = "v1"
    region_row = tank_row - 2
    station_row = tank_row - 1

    if region_row >= 1:
        col_a_reg = normalize_header(sheet.cell(region_row, 1).value)
        if col_a_reg in {"REGIONS", "REGION"}:
            version = "v2"
        else:
            for c in range(2, max_c + 1):
                val = normalize_header(sheet.cell(region_row, c).value)
                if any(tok in val for tok in ("LAGOS", "OGUN", "OYO", "OVERALL")):
                    version = "v2"
                    break

    if version == "v1" and station_row >= 1:
        for c in range(2, max_c + 1):
            val = normalize_header(sheet.cell(station_row, c).value)
            if val in {"LAGOS TOTAL", "OGUN TOTAL", "OYO TOTAL"}:
                version = "v2"
                break

    return tank_row, version


def detect_protected_trailing_columns_count(sheet: Worksheet, header_row_for_tanks: int) -> int:
    """Detects how many trailing summary columns sit at the right edge of the Gear sheet."""
    station_row = header_row_for_tanks - 1
    if station_row < 1:
        return 0
    max_c = sheet.max_column or 1
    # Find last non-empty column in tank/station header rows
    last_active_col = max_c
    while last_active_col > 1:
        t_val = sheet.cell(header_row_for_tanks, last_active_col).value
        s_val = get_merged_or_cell_value(sheet, station_row, last_active_col)
        if t_val not in (None, "") or s_val not in (None, ""):
            break
        last_active_col -= 1

    trailing = 0
    col = last_active_col
    while col > 1:
        s_val = get_merged_or_cell_value(sheet, station_row, col)
        t_val = sheet.cell(header_row_for_tanks, col).value
        if s_val not in (None, "") and is_subtotal_or_meta_station(s_val):
            trailing += 1
            col -= 1
        elif (t_val is None or str(t_val).strip() == "") and trailing > 0:
            # Stop before spacer column
            break
        else:
            break
    return trailing


def _non_total_tank_columns(sheet: Worksheet, header_row_for_tanks: int, protected_trailing: int) -> list[int]:
    cols: list[int] = []
    max_c = sheet.max_column or 1
    for c in range(2, max_c + 1):
        if is_protected_column(sheet, c, protected_trailing, header_row_for_tanks=header_row_for_tanks):
            continue
        raw_t = sheet.cell(header_row_for_tanks, c).value
        if raw_t is None or str(raw_t).strip() == "":
            continue
        if normalize_tank_name(raw_t):
            cols.append(c)
    return cols


def _is_meter_row_label(label: str) -> bool:
    return label in {"SALES (METER)", "SALES METER", "METER SALES"} or (
        "SALES" in label and "METER" in label
    )


def scan_report_blocks(
    sheet: Worksheet,
    header_row_for_tanks: int,
    protected_trailing: int = 2,
) -> list[ReportBlockInfo]:
    """Scans the master Gear worksheet for all 6-row daily report blocks below the tank header row."""
    blocks: list[ReportBlockInfo] = []
    max_r = sheet.max_row or header_row_for_tanks
    tank_cols = _non_total_tank_columns(sheet, header_row_for_tanks, protected_trailing)

    r = header_row_for_tanks + 1
    while r <= max_r:
        label = normalize_header(sheet.cell(r, 1).value)
        if _is_meter_row_label(label):
            dip_r = r + 1
            act_r = r + 2
            exp_r = r + 3
            pct_r = r + 4
            avg_r = r + 5

            pct_label_val = sheet.cell(pct_r, 1).value if pct_r <= max_r + 5 else None
            month_day, raw_date_lbl = parse_gear_label_month_day(pct_label_val)

            # Determine whether this 6-row block already contains actual station data/formulas
            is_pop = False
            for c in tank_cols:
                m_val = sheet.cell(r, c).value
                d_val = sheet.cell(dip_r, c).value
                p_val = sheet.cell(pct_r, c).value
                if isinstance(m_val, (int, float, Decimal)) and float(m_val) != 0.0:
                    is_pop = True
                    break
                if isinstance(d_val, (int, float, Decimal)) and float(d_val) != 0.0:
                    is_pop = True
                    break
                if isinstance(p_val, str) and p_val.strip().startswith("="):
                    is_pop = True
                    break

            blocks.append(
                ReportBlockInfo(
                    sales_meter_row=r,
                    sales_dipping_row=dip_r,
                    actual_gear_row=act_r,
                    expected_gear_row=exp_r,
                    gear_percent_row=pct_r,
                    average_gear_row=avg_r,
                    month_day=month_day,
                    date_label_raw=raw_date_lbl,
                    is_populated=is_pop,
                )
            )
            r += 6
        else:
            r += 1

    # Fallback for unlabeled legacy/synthetic sheets that only have running average formulas in tank columns
    if not blocks and max_r > header_row_for_tanks:
        for scan_r in range(max_r, header_row_for_tanks, -1):
            has_avg_formula = False
            for c in tank_cols[:20]:
                v = sheet.cell(scan_r, c).value
                if isinstance(v, str) and AVG_FORMULA_DETECT_RE.match(v.strip().upper()):
                    has_avg_formula = True
                    break
            if has_avg_formula:
                start_r = max(header_row_for_tanks + 1, scan_r - 5)
                blocks.append(
                    ReportBlockInfo(
                        sales_meter_row=start_r,
                        sales_dipping_row=min(start_r + 1, scan_r),
                        actual_gear_row=min(start_r + 2, scan_r),
                        expected_gear_row=min(start_r + 3, scan_r),
                        gear_percent_row=min(start_r + 4, scan_r),
                        average_gear_row=scan_r,
                        month_day=None,
                        date_label_raw=None,
                        is_populated=True,
                    )
                )
                break

    return blocks


def infer_expected_month_and_year(
    blocks: list[ReportBlockInfo],
    master_filename: str | None = None,
    source_filenames: list[str] | None = None,
) -> tuple[int | None, int]:
    """Infers the target calendar month and year from existing master blocks and workbook filenames."""
    inferred_month: int | None = None
    inferred_year: int | None = None

    # 1. Month from populated blocks in master sheet
    block_months = [b.month_day[0] for b in blocks if b.is_populated and b.month_day is not None]
    if block_months:
        inferred_month = Counter(block_months).most_common(1)[0][0]

    # 2. Month & Year from master filename
    if master_filename:
        m_upper = master_filename.upper()
        if inferred_month is None:
            for mname, mnum in sorted(MONTH_NAME_TO_INT.items(), key=lambda kv: -len(kv[0])):
                if re.search(r"\b" + mname + r"\b", m_upper):
                    inferred_month = mnum
                    break
        yr_match = re.search(r"\b(20\d{2})\b", m_upper)
        if yr_match:
            inferred_year = int(yr_match.group(1))

    # 3. Month & Year from uploaded station filenames
    if source_filenames and (inferred_month is None or inferred_year is None):
        fn_months: list[int] = []
        fn_years: list[int] = []
        ordered_months = sorted(MONTH_NAME_TO_INT.items(), key=lambda kv: -len(kv[0]))
        for fn in source_filenames:
            fn_upper = fn.upper()
            for mname, mnum in ordered_months:
                if re.search(r"\b" + mname + r"\b", fn_upper):
                    fn_months.append(mnum)
                    break
            ym = re.search(r"\b(20\d{2})\b", fn_upper)
            if ym:
                fn_years.append(int(ym.group(1)))
        if inferred_month is None and fn_months:
            inferred_month = Counter(fn_months).most_common(1)[0][0]
        if inferred_year is None and fn_years:
            inferred_year = Counter(fn_years).most_common(1)[0][0]

    return inferred_month, (inferred_year or date.today().year)


def select_batch_report_date(
    extracted_dates: list[date],
    blocks: list[ReportBlockInfo],
    inferred_month: int | None,
    inferred_year: int,
) -> date | None:
    """Determines the target report date from station sheets (majority date) or master block progression."""
    if extracted_dates:
        counts = Counter(extracted_dates)
        best_count = counts.most_common(1)[0][1]
        # Break ties in favor of the latest date
        top_dates = [d for d, cnt in counts.items() if cnt == best_count]
        return max(top_dates)

    # Fallback: advance +1 day from the last populated block's date in the master sheet
    populated_with_dates = [b for b in blocks if b.is_populated and b.month_day is not None]
    if populated_with_dates:
        last_m, last_d = populated_with_dates[-1].month_day  # type: ignore[misc]
        try:
            return date(inferred_year, last_m, last_d) + timedelta(days=1)
        except ValueError:
            pass

    if not any(b.is_populated for b in blocks) and inferred_month is not None:
        return date(inferred_year, inferred_month, 1)

    return None


def resolve_gear_layout(
    sheet: Worksheet,
    config: GearConfig,
    extracted_station_dates: list[date],
    master_filename: str | None = None,
    source_filenames: list[str] | None = None,
) -> ResolvedGearLayout:
    """Resolves header rows, target 6-row block, gap row, previous average row, and date label."""
    auto_tank_row, version = detect_tank_header_row_and_version(sheet)
    tank_row = config.header_row_for_tanks if config.header_row_for_tanks is not None else auto_tank_row
    prot_cols = (
        config.protected_last_columns_count
        if config.protected_last_columns_count is not None
        else detect_protected_trailing_columns_count(sheet, tank_row)
    )

    blocks = scan_report_blocks(sheet, tank_row, protected_trailing=prot_cols)
    populated_blocks = [b for b in blocks if b.is_populated]
    inferred_month, inferred_year = infer_expected_month_and_year(
        blocks, master_filename=master_filename, source_filenames=source_filenames
    )
    report_date = select_batch_report_date(
        extracted_station_dates, blocks, inferred_month=inferred_month, inferred_year=inferred_year
    )
    report_date_label = format_short_date_label(report_date) if report_date is not None else None

    # Infer standard blank gap rows between consecutive report blocks (standard template uses 1 gap row)
    gap_rows = 1
    if len(populated_blocks) >= 2:
        inferred_gap = populated_blocks[-1].sales_meter_row - populated_blocks[-2].average_gear_row - 1
        if 0 <= inferred_gap <= 5:
            gap_rows = inferred_gap

    # Respect explicit row overrides when all 6 target rows were explicitly passed in GearConfig
    if config.has_explicit_target_rows():
        target_meter = int(config.sales_meter_row)  # type: ignore[arg-type]
        prior_pct_rows = [b.gear_percent_row for b in populated_blocks if b.average_gear_row < target_meter]
        donor_start = populated_blocks[-1].sales_meter_row if populated_blocks else None
        return ResolvedGearLayout(
            sheet_name=sheet.title,
            template_version=version,
            header_row_for_tanks=tank_row,
            sales_meter_row=target_meter,
            sales_dipping_row=int(config.sales_dipping_row),  # type: ignore[arg-type]
            actual_gear_row=int(config.actual_gear_row),  # type: ignore[arg-type]
            expected_gear_row=int(config.expected_gear_row),  # type: ignore[arg-type]
            gear_percent_row=int(config.gear_percent_row),  # type: ignore[arg-type]
            average_gear_row=int(config.average_gear_row),  # type: ignore[arg-type]
            previous_average_gear_row=config.previous_average_gear_row,
            protected_last_columns_count=prot_cols,
            report_date=report_date,
            report_date_label=report_date_label,
            is_in_place_update=any(b.sales_meter_row == target_meter and b.is_populated for b in blocks),
            gap_rows=gap_rows,
            donor_block_start_row=donor_start,
            prior_gear_percent_rows=prior_pct_rows,
            subsequent_blocks=[b for b in populated_blocks if b.sales_meter_row > target_meter],
        )

    # 1. Check if a populated block already exists for this exact (month, day) -> In-Place Update!
    if report_date is not None:
        target_md = (report_date.month, report_date.day)
        for idx, blk in enumerate(populated_blocks):
            if blk.month_day == target_md:
                prev_avg = populated_blocks[idx - 1].average_gear_row if idx > 0 else None
                prior_pct = [b.gear_percent_row for b in populated_blocks[:idx]]
                donor_start = populated_blocks[idx - 1].sales_meter_row if idx > 0 else blk.sales_meter_row
                return ResolvedGearLayout(
                    sheet_name=sheet.title,
                    template_version=version,
                    header_row_for_tanks=tank_row,
                    sales_meter_row=blk.sales_meter_row,
                    sales_dipping_row=blk.sales_dipping_row,
                    actual_gear_row=blk.actual_gear_row,
                    expected_gear_row=blk.expected_gear_row,
                    gear_percent_row=blk.gear_percent_row,
                    average_gear_row=blk.average_gear_row,
                    previous_average_gear_row=prev_avg,
                    protected_last_columns_count=prot_cols,
                    report_date=report_date,
                    report_date_label=report_date_label,
                    is_in_place_update=True,
                    gap_rows=gap_rows,
                    donor_block_start_row=donor_start,
                    prior_gear_percent_rows=prior_pct,
                    subsequent_blocks=populated_blocks[idx + 1 :],
                )

    # 2. Check if there is an already pre-labeled unpopulated skeleton block ready after last populated block
    after_row = populated_blocks[-1].average_gear_row if populated_blocks else tank_row
    unpopulated_after = [b for b in blocks if not b.is_populated and b.sales_meter_row > after_row]
    if unpopulated_after:
        skel = unpopulated_after[0]
        prev_avg = populated_blocks[-1].average_gear_row if populated_blocks else None
        donor_start = populated_blocks[-1].sales_meter_row if populated_blocks else skel.sales_meter_row
        prior_pct = [b.gear_percent_row for b in populated_blocks]
        actual_gap = max(0, skel.sales_meter_row - after_row - 1)
        return ResolvedGearLayout(
            sheet_name=sheet.title,
            template_version=version,
            header_row_for_tanks=tank_row,
            sales_meter_row=skel.sales_meter_row,
            sales_dipping_row=skel.sales_dipping_row,
            actual_gear_row=skel.actual_gear_row,
            expected_gear_row=skel.expected_gear_row,
            gear_percent_row=skel.gear_percent_row,
            average_gear_row=skel.average_gear_row,
            previous_average_gear_row=prev_avg,
            protected_last_columns_count=prot_cols,
            report_date=report_date,
            report_date_label=report_date_label,
            is_in_place_update=False,
            gap_rows=actual_gap,
            donor_block_start_row=donor_start,
            prior_gear_percent_rows=prior_pct,
            subsequent_blocks=[],
        )

    # 3. Append a new 6-row daily report block with the required blank gap row!
    if populated_blocks:
        last_blk = populated_blocks[-1]
        start_r = last_blk.average_gear_row + gap_rows + 1
        prev_avg = last_blk.average_gear_row
        donor_start = last_blk.sales_meter_row
        prior_pct = [b.gear_percent_row for b in populated_blocks]
    else:
        start_r = tank_row + gap_rows + 1
        prev_avg = None
        donor_start = None
        prior_pct = []

    return ResolvedGearLayout(
        sheet_name=sheet.title,
        template_version=version,
        header_row_for_tanks=tank_row,
        sales_meter_row=start_r,
        sales_dipping_row=start_r + 1,
        actual_gear_row=start_r + 2,
        expected_gear_row=start_r + 3,
        gear_percent_row=start_r + 4,
        average_gear_row=start_r + 5,
        previous_average_gear_row=prev_avg,
        protected_last_columns_count=prot_cols,
        report_date=report_date,
        report_date_label=report_date_label,
        is_in_place_update=False,
        gap_rows=gap_rows,
        donor_block_start_row=donor_start,
        prior_gear_percent_rows=prior_pct,
        subsequent_blocks=[],
    )


def _copy_cell_formatting(src_cell: Any, dst_cell: Any) -> None:
    if src_cell is not None and src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def prepare_target_block_in_sheet(sheet: Worksheet, layout: ResolvedGearLayout) -> None:
    """Applies row labels, row heights, and cell formatting/number-formats for the target 6-row block."""
    target_rows = [
        layout.sales_meter_row,
        layout.sales_dipping_row,
        layout.actual_gear_row,
        layout.expected_gear_row,
        layout.gear_percent_row,
        layout.average_gear_row,
    ]
    gear_pct_title = (
        f"GEAR % ({layout.report_date_label})" if layout.report_date_label else "GEAR %"
    )
    default_labels = [
        "SALES (METER)",
        "SALES (DIPPING)",
        "ACTUAL GEAR",
        "EXPECTED GEAR",
        gear_pct_title,
        "AVERAGE GEAR",
    ]

    max_c = sheet.max_column or 1
    station_row = layout.header_row_for_tanks - 1

    # Clone formatting from donor block when appending a new block (or filling an unformatted skeleton)
    if not layout.is_in_place_update and layout.donor_block_start_row is not None:
        donor_start = layout.donor_block_start_row
        if donor_start != layout.sales_meter_row:
            for offset, dst_r in enumerate(target_rows):
                src_r = donor_start + offset
                src_rd = sheet.row_dimensions.get(src_r)
                if src_rd and src_rd.height is not None:
                    sheet.row_dimensions[dst_r].height = src_rd.height
                for c in range(1, max_c + 1):
                    _copy_cell_formatting(sheet.cell(src_r, c), sheet.cell(dst_r, c))

    elif not layout.is_in_place_update and layout.donor_block_start_row is None:
        # Brand-new monthly template with no prior blocks: apply clean standard accounting number formats
        for offset, dst_r in enumerate(target_rows):
            sheet.cell(dst_r, 1).number_format = DEFAULT_TANK_NUM_FMT
            for c in range(2, max_c + 1):
                t_val = sheet.cell(layout.header_row_for_tanks, c).value
                s_val = get_merged_or_cell_value(sheet, station_row, c) if station_row >= 1 else None
                if t_val in (None, "") and s_val in (None, ""):
                    continue
                is_tot = s_val not in (None, "") and is_subtotal_or_meta_station(s_val)
                if is_tot and offset < 4:
                    sheet.cell(dst_r, c).number_format = DEFAULT_TOTAL_NUM_FMT
                else:
                    sheet.cell(dst_r, c).number_format = DEFAULT_TANK_NUM_FMT

    # Write / update Column A labels cleanly
    for offset, (dst_r, fallback_lbl) in enumerate(zip(target_rows, default_labels)):
        existing_a = sheet.cell(dst_r, 1).value
        if offset == 4:
            # Always ensure GEAR % row displays the resolved date label when available
            if layout.report_date_label:
                sheet.cell(dst_r, 1).value = gear_pct_title
            elif existing_a in (None, ""):
                sheet.cell(dst_r, 1).value = fallback_lbl
        else:
            if not layout.is_in_place_update or existing_a in (None, ""):
                # Preserve donor Column A text only if it had matching semantic label, else standard label
                sheet.cell(dst_r, 1).value = fallback_lbl
