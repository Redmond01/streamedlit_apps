from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
import re

from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from core.gear.matcher import _normalize_station_name, _station_match_score
from .config import SalesConfig
from .extractors import _parse_date_str

NON_STATION_EXACT_HEADERS = {"DATE", "STATION", "OVERALL", "REGION"}

SALES_NOISE_PAT = re.compile(
    r"\b(SYNCED|SYNC|FILLED|AUTOFILL|AUTO|UPDATED|DAILY|SALES|REPORT|CNG|SCM|LPG|PMS|AGO|20\d{6})\b"
)


def _normalize_sales_station_key(value: str) -> str:
    """Normalizes a station filename or header while stripping sales/sync workflow noise tokens."""
    base = _normalize_station_name(value)
    cleaned = SALES_NOISE_PAT.sub(" ", base)
    return re.sub(r"\s+", " ", cleaned).strip()


def _extract_station_numbers(normalized_key: str) -> set[str]:
    """Extracts trailing/small station index digits (e.g. '1', '2', '3', '4') from a normalized station key."""
    return set(re.findall(r"\b(\d{1,2})\b", normalized_key))


def is_subtotal_or_meta_header(text: str) -> bool:
    """Returns True if a column header represents DATE, a regional/overall TOTAL, or metadata rather than a station."""
    upper = text.strip().upper()
    if not upper:
        return True
    if upper in NON_STATION_EXACT_HEADERS:
        return True
    if "TOTAL" in upper or "REGION" in upper:
        return True
    return False


def detect_header_row(sheet: Worksheet, fallback_row: int = 2) -> int:
    """Auto-detects the station header row by locating 'DATE' in Column A (supports both v1 and v2 templates)."""
    max_r = min(sheet.max_row or 10, 10)
    max_c = min(sheet.max_column or 75, 75)

    for r in range(1, max_r + 1):
        col_a = str(sheet.cell(r, 1).value or "").strip().upper()
        if col_a in {"DATE", "DATE:"}:
            # Confirm there is at least one non-empty station header to the right
            has_right_headers = any(
                sheet.cell(r, c).value not in (None, "")
                for c in range(2, max_c + 1)
            )
            if has_right_headers:
                return r

    return fallback_row


def detect_template_version(workbook: Workbook, config: SalesConfig) -> str:
    """Detects whether the master sales workbook uses the v1 (flat A-Z) or v2 (regional + CNG) layout."""
    if config.cng_sheet_name in workbook.sheetnames:
        return "v2"

    for sname, fb_row in (
        (config.pms_sheet_name, config.pms_header_row),
        (config.ago_sheet_name, config.ago_header_row),
        (config.lpg_sheet_name, config.lpg_header_row),
    ):
        if sname not in workbook.sheetnames:
            continue
        ws = workbook[sname]
        h_row = detect_header_row(ws, fb_row)
        max_c = min(ws.max_column or 75, 75)

        # Check for regional subtotal headers (e.g. LAGOS TOTAL, OGUN TOTAL, OYO TOTAL)
        for c in range(2, max_c + 1):
            hdr = str(ws.cell(h_row, c).value or "").strip().upper()
            if hdr in {"LAGOS TOTAL", "OGUN TOTAL", "OYO TOTAL"}:
                return "v2"

        # Check banner row above header row for regional groupings
        if h_row > 1:
            for c in range(2, max_c + 1):
                banner = str(ws.cell(h_row - 1, c).value or "").strip().upper()
                if any(reg in banner for reg in ("LAGOS", "OGUN", "OYO")):
                    return "v2"

    return "v1"


def build_station_column_map(sheet: Worksheet, header_row: int) -> dict[int, str]:
    """Builds a mapping from column index to station header name.

    Excludes Column 1 (DATE), blank spacer columns, regional subtotal columns (e.g. LAGOS TOTAL,
    OGUN TOTAL, OYO TOTAL), and the overall summary TOTAL column.
    """
    column_map: dict[int, str] = {}
    max_c = sheet.max_column or 75
    for col_idx in range(2, max_c + 1):
        val = sheet.cell(header_row, col_idx).value
        if val is None:
            continue
        cleaned = str(val).strip()
        if is_subtotal_or_meta_header(cleaned):
            continue
        column_map[col_idx] = cleaned
    return column_map


def is_same_canonical_station(primary_station: str, candidate_station: str) -> bool:
    """Checks whether two matched headers across different sheets (e.g. PMS vs LPG/CNG) refer to the same station."""
    k1 = _normalize_sales_station_key(primary_station)
    k2 = _normalize_sales_station_key(candidate_station)
    if not k1 or not k2:
        return False
    if k1 == k2:
        return True

    # Enforce station number agreement (e.g. CARGO 1 != CARGO 2)
    nums1 = _extract_station_numbers(k1)
    nums2 = _extract_station_numbers(k2)
    if (nums1 or nums2) and nums1 != nums2:
        return False

    tokens1 = set(k1.split())
    tokens2 = set(k2.split())
    # Allow subset token containment such as 'IKORODU' <-> 'OJOGBE IKORODU'
    if tokens1 and tokens2 and (tokens1.issubset(tokens2) or tokens2.issubset(tokens1)):
        return True

    return False


def match_station_column(
    station_source_name: str,
    column_map: dict[int, str],
    threshold: float = 0.50,
) -> tuple[int | None, str, float]:
    """Matches a station source file or name to a column in the destination sheet.

    Returns:
        (col_index, matched_station_name, score)
    """
    if not column_map:
        return None, "NO_COLUMNS", 0.0

    source_stem = Path(station_source_name).stem
    # Replace underscores with spaces before normalization so 'Epe_2_sgr_synced' tokenizes cleanly
    source_key = _normalize_sales_station_key(source_stem.replace("_", " "))
    source_nums = _extract_station_numbers(source_key)

    candidates: list[tuple[float, int, str]] = []
    for col_idx, header_name in column_map.items():
        station_key = _normalize_sales_station_key(header_name)
        station_nums = _extract_station_numbers(station_key)

        # Prevent cross-number false positives (e.g. Cargo 1 -> CARGO 2, Eleko 2 -> ELEKO 1)
        if source_nums and station_nums and source_nums != station_nums:
            score = 0.0
        elif bool(source_nums) != bool(station_nums):
            # One has a station number (e.g. 'SAGAM 2') and the other has none (e.g. 'CHALLENGE')
            score = 0.0
        else:
            score = _station_match_score(source_key, station_key)

        candidates.append((score, col_idx, header_name))

    candidates.sort(key=lambda item: item[0], reverse=True)
    best_score, best_col, best_name = candidates[0]

    if best_score < threshold:
        return None, f"UNMATCHED ({best_name})", best_score

    return best_col, best_name, best_score


def match_cng_station_column(
    station_source_name: str,
    column_map: dict[int, str],
    threshold: float = 0.50,
    cng_workbook_path: Path | None = None,
) -> tuple[int | None, str, float]:
    """Matches a dedicated CNG workbook to a station column on the master CNG worksheet.

    1. Attempts standard fuzzy station matching from the filename (e.g. 'SHAPADE CNG sgr.xlsx' -> 'SHAPADE').
    2. If the filename omits the station name (e.g. 'DECEMBER CNG.xlsx', 'CNG REPORT.xlsx') and the master
       CNG sheet contains only a single station column (e.g. 'SHAPADE'), binds directly to that column.
    3. If multiple CNG station columns exist and filename lacks a match, checks POS terminal identifiers
       in the CNG workbook (e.g. SGR 430-439 -> SHAPADE) as a secondary signal.
    """
    if not column_map:
        return None, "NO_COLUMNS", 0.0

    col, name, score = match_station_column(station_source_name, column_map, threshold=threshold)
    if col is not None:
        return col, name, score

    # Single-station CNG sheet auto-binding for dedicated CNG uploads (e.g. 'CNG REPORT.xlsx' -> 'SHAPADE')
    if len(column_map) == 1:
        only_col, only_name = next(iter(column_map.items()))
        return only_col, only_name, 1.0

    # Multi-station fallback: check Shapade CNG POS terminal range SGR 430..439 if workbook path is available
    if cng_workbook_path is not None:
        import openpyxl
        wb_peek = None
        try:
            wb_peek = openpyxl.load_workbook(cng_workbook_path, read_only=True, data_only=True)
            ws_peek = wb_peek.worksheets[0]
            for row in ws_peek.iter_rows(min_row=55, max_row=65, max_col=18, values_only=True):
                row_txt = " ".join(str(v or "").upper() for v in row)
                if any(f"SGR {n}" in row_txt for n in range(430, 440)):
                    return match_station_column("SHAPADE", column_map, threshold=threshold)
        except Exception:
            pass
        finally:
            if wb_peek is not None:
                try:
                    wb_peek.close()
                except Exception:
                    pass

    return col, name, score


def build_date_row_map(sheet: Worksheet) -> dict[date, int]:
    """Scans Column A of a sheet to build a mapping from calendar date to row index."""
    date_map: dict[date, int] = {}
    max_r = sheet.max_row or 40

    for row_idx in range(1, max_r + 1):
        val = sheet.cell(row_idx, 1).value
        if isinstance(val, (datetime, date)):
            d = val.date() if isinstance(val, datetime) else val
            date_map[d] = row_idx
        elif isinstance(val, str):
            parsed = _parse_date_str(val)
            if parsed:
                date_map[parsed] = row_idx

    return date_map
