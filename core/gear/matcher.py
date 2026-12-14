from __future__ import annotations

from difflib import SequenceMatcher
from pathlib import Path
import re
from typing import Any

from openpyxl.worksheet.worksheet import Worksheet

from .config import GearConfig
from .utils import normalize_tank_name


NON_STATION_META_HEADERS = {
    "STATION",
    "STATIONS",
    "REGION",
    "REGIONS",
    "OVERALL",
    "TANKS",
    "TANK",
    "DATE",
}

WORKFLOW_NOISE_PAT = re.compile(
    r"\b(SYNCED|SYNC|FILLED|AUTOFILL|AUTO|UPDATED|DAILY|SALES|REPORT|GEAR|20\d{6})\b"
)


def is_subtotal_or_meta_station(value: Any) -> bool:
    if value is None:
        return True
    upper = re.sub(r"\s+", " ", str(value).strip().upper())
    if not upper:
        return True
    if upper in NON_STATION_META_HEADERS:
        return True
    if "TOTAL" in upper or "OVERALL" in upper or "REGION" in upper:
        return True
    return False


def get_merged_or_cell_value(sheet: Worksheet, row: int, col: int) -> Any:
    if row < 1 or col < 1:
        return None
    val = sheet.cell(row, col).value
    if val not in (None, ""):
        return val
    for rng in sheet.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return sheet.cell(rng.min_row, rng.min_col).value
    return None


def is_protected_column(
    sheet: Worksheet,
    col_idx: int,
    protected_last_columns_count: int | None,
    header_row_for_tanks: int | None = None,
) -> bool:
    if col_idx <= 1:
        return True
    if protected_last_columns_count and protected_last_columns_count > 0:
        first_protected = sheet.max_column - protected_last_columns_count + 1
        if col_idx >= first_protected:
            return True
    if header_row_for_tanks is not None and header_row_for_tanks > 1:
        station_val = get_merged_or_cell_value(sheet, header_row_for_tanks - 1, col_idx)
        if station_val not in (None, "") and is_subtotal_or_meta_station(station_val):
            return True
    return False


def match_station_columns(
    sheet: Worksheet,
    config: GearConfig,
    source_filename: str,
    source_tanks: set[str],
    header_row_for_tanks: int | None = None,
    protected_last_columns_count: int | None = None,
) -> tuple[dict[str, int], str, float]:
    """Matches a source file to a station column block in the master Gear sheet.

    Returns:
        (tank_to_column_dict, matched_station_name, match_score)
    """
    tank_row = header_row_for_tanks if header_row_for_tanks is not None else (config.header_row_for_tanks or 2)
    prot_cols = (
        protected_last_columns_count
        if protected_last_columns_count is not None
        else (config.protected_last_columns_count if config.protected_last_columns_count is not None else 2)
    )
    station_row = tank_row - 1
    candidates = _station_blocks(sheet, station_row, tank_row=tank_row) if station_row >= 1 else []

    block, best_unmatched_score = _station_block_for_source_from_candidates(
        candidates, source_filename
    )
    if block:
        start_col, end_col, station_name, score = block
    elif not candidates:
        # Single-station fallback only when sheet has no station header blocks at all
        start_col, end_col = 2, sheet.max_column
        station_name = "DEFAULT_SHEET_SCAN"
        score = 1.0
    else:
        return {}, "UNMATCHED", best_unmatched_score

    block_tanks: list[tuple[int, str]] = []
    for col_idx in range(start_col, end_col + 1):
        if is_protected_column(sheet, col_idx, prot_cols, header_row_for_tanks=tank_row):
            continue
        raw_tank = sheet.cell(tank_row, col_idx).value
        if raw_tank is None or str(raw_tank).strip() == "":
            continue
        tank = normalize_tank_name(raw_tank)
        if tank and (tank.startswith("PMS") or tank.startswith("AGO")):
            block_tanks.append((col_idx, tank))

    resolved = _resolve_tank_columns(block_tanks, source_tanks)
    return resolved, station_name, score


def _station_block_for_source(
    sheet: Worksheet,
    config: GearConfig,
    source_filename: str,
) -> tuple[int, int, str, float] | None:
    tank_row = config.header_row_for_tanks or 2
    station_row = tank_row - 1
    if station_row < 1:
        return None
    candidates = _station_blocks(sheet, station_row, tank_row=tank_row)
    block, _ = _station_block_for_source_from_candidates(candidates, source_filename)
    return block


def _extract_station_numbers(normalized_key: str) -> set[str]:
    return set(re.findall(r"\b(\d{1,2})\b", normalized_key))


def _strip_station_numbers(normalized_key: str) -> str:
    return re.sub(r"\s+", " ", re.sub(r"\b\d{1,2}\b", " ", normalized_key)).strip()


def _station_block_for_source_from_candidates(
    candidates: list[tuple[int, int, str]],
    source_filename: str,
) -> tuple[tuple[int, int, str, float] | None, float]:
    if not candidates:
        return None, 0.0

    source_key = _normalize_station_name(Path(source_filename).stem)
    source_nums = _extract_station_numbers(source_key)
    source_base = _strip_station_numbers(source_key)

    normalized_candidates = [
        (start_col, end_col, station_name, _normalize_station_name(station_name))
        for start_col, end_col, station_name in candidates
    ]
    all_station_keys = {st_key for _, _, _, st_key in normalized_candidates}
    base_counts: dict[str, int] = {}
    for _, _, _, st_key in normalized_candidates:
        b = _strip_station_numbers(st_key)
        base_counts[b] = base_counts.get(b, 0) + 1

    scored: list[tuple[float, int, int, str]] = []
    for start_col, end_col, station_name, station_key in normalized_candidates:
        st_nums = _extract_station_numbers(station_key)
        st_base = _strip_station_numbers(station_key)

        if source_nums and st_nums and source_nums != st_nums:
            # Explicit station number conflict (e.g. Eleko 1 vs Eleko 2, Sagam 3 vs Sagam 4)
            score = 0.0
        elif source_nums == {"1"} and not st_nums and f"{st_base} 1" not in all_station_keys:
            # Implicit '1' on sheet (e.g. 'IBA 1' -> 'IBA (TA)', 'IJEGUN 1' -> 'IJEGUN')
            score = _station_match_score(source_base, st_base)
        elif not source_nums and st_nums:
            # Source has no number, candidate has a number (e.g. 'TOLLGATE' -> 'TOLL GATE 2 OBX')
            # Only allow if no other station shares this base name!
            if base_counts.get(st_base, 0) == 1:
                score = _station_match_score(source_base, st_base)
            else:
                score = 0.0
        elif source_nums and not st_nums:
            # Source has number > 1 (e.g. 'IBA 2') while candidate has none ('IBA') -> conflict if sibling exists
            if base_counts.get(st_base, 0) == 1 and source_base == st_base:
                score = _station_match_score(source_base, st_base)
            else:
                score = 0.0
        else:
            score = _station_match_score(source_key, station_key)

        scored.append((score, start_col, end_col, station_name))

    scored.sort(reverse=True, key=lambda item: item[0])
    best_score, start_col, end_col, station_name = scored[0]
    if best_score < 0.45:
        return None, best_score
    return (start_col, end_col, station_name, best_score), best_score


def _station_blocks(
    sheet: Worksheet,
    station_row: int,
    tank_row: int | None = None,
) -> list[tuple[int, int, str]]:
    blocks: list[tuple[int, int, str]] = []
    merged_occupied: set[tuple[int, int]] = set()

    for merged_range in sheet.merged_cells.ranges:
        if merged_range.min_row <= station_row <= merged_range.max_row:
            merged_occupied.add((merged_range.min_col, merged_range.max_col))
            value = sheet.cell(merged_range.min_row, merged_range.min_col).value
            if value and not is_subtotal_or_meta_station(value):
                blocks.append((merged_range.min_col, merged_range.max_col, str(value).strip()))

    non_empty_cols = [
        col_idx
        for col_idx in range(2, sheet.max_column + 1)
        if sheet.cell(station_row, col_idx).value not in (None, "")
    ]
    for idx, col_idx in enumerate(non_empty_cols):
        raw_val = sheet.cell(station_row, col_idx).value
        value = str(raw_val).strip()
        if is_subtotal_or_meta_station(value):
            continue
        if any(start <= col_idx <= end for start, end in merged_occupied):
            continue

        # Determine end boundary before next non-empty station header, merged block, or spacer column
        hard_stop = non_empty_cols[idx + 1] - 1 if idx + 1 < len(non_empty_cols) else sheet.max_column
        for m_start, _ in merged_occupied:
            if col_idx < m_start <= hard_stop:
                hard_stop = m_start - 1
        end_col = col_idx
        if tank_row is not None:
            for c in range(col_idx, hard_stop + 1):
                t_val = sheet.cell(tank_row, c).value
                if t_val is None or str(t_val).strip() == "":
                    break
                st_at_c = get_merged_or_cell_value(sheet, station_row, c)
                if c > col_idx and st_at_c not in (None, "") and is_subtotal_or_meta_station(st_at_c):
                    break
                end_col = c
        else:
            end_col = hard_stop
        blocks.append((col_idx, end_col, value))

    blocks.sort(key=lambda item: item[0])

    # Rescue unmerged orphan leading tank columns (e.g. AD2 blank with AD3='PMS 1' right before AE2:AH2='IBA 2')
    if tank_row is not None and blocks:
        claimed_cols = {c for s, e, _ in blocks for c in range(s, e + 1)}
        # Iterate right-to-left so consecutive leading orphan tank columns attach cleanly
        for b_idx in range(len(blocks) - 1, -1, -1):
            b_start, b_end, b_name = blocks[b_idx]
            while b_start > 2 and (b_start - 1) not in claimed_cols:
                prev_c = b_start - 1
                st_val = get_merged_or_cell_value(sheet, station_row, prev_c)
                if st_val not in (None, ""):
                    break
                raw_t = sheet.cell(tank_row, prev_c).value
                if raw_t is None or str(raw_t).strip() == "":
                    break
                # Only rescue numbered tank headers (e.g. 'PMS 1'), never summary 'PMS'/'AGO'
                if not re.search(r"\b(PMS|AGO)\s*\d+\b", str(raw_t).upper().replace("AG0", "AGO")):
                    break
                norm_t = normalize_tank_name(raw_t)
                existing_tanks = {
                    normalize_tank_name(sheet.cell(tank_row, c).value)
                    for c in range(b_start, b_end + 1)
                }
                if norm_t and norm_t not in existing_tanks:
                    b_start = prev_c
                    claimed_cols.add(prev_c)
                    blocks[b_idx] = (b_start, b_end, b_name)
                else:
                    break

    return blocks


def _normalize_station_name(value: str) -> str:
    text = value.upper().replace("_", " ")
    text = re.sub(r"\.XLSX?$|\.XLSM$", " ", text)
    text = re.sub(r"\(([^)]*)\)", _parenthetical_station_text, text)
    text = WORKFLOW_NOISE_PAT.sub(" ", text)
    # Strip all calendar month names and common abbreviations
    months_pat = (
        r"\b(JANUARY|FEBRUARY|MARCH|APRIL|MAY|JUNE|JULY|AUGUST|SEPTEMBER|OCTOBER|NOVEMBER|DECEMBER|"
        r"JAN|FEB|MAR|APR|JUN|JUL|AUG|SEP|SEPT|OCT|NOV|DEC)\b"
    )
    text = re.sub(months_pat, " ", text)
    # Strip 4-digit years (e.g. 2024, 2025, 2026, 2027)
    text = re.sub(r"\b20\d{2}\b", " ", text)
    text = text.replace("TOLL GATE", "TOLLGATE")
    # Insert space if station suffix is attached directly to digit (e.g. '1sgr' -> '1 sgr')
    text = re.sub(r"(\d+)(SGR|OBX|TA|AGS)", r"\1 \2", text)
    text = re.sub(r"\b(SGR|OBX|TA|AGS)\b", " ", text)
    text = re.sub(r"\bGATE\b", " ", text)
    text = re.sub(r"\bODE\b", " ", text)
    text = re.sub(r"\bROAD\b", " ", text)
    text = text.replace("OGBOMOSHO", "OGBOMOSO")
    text = text.replace("IJEBUODE", "IJEBU")
    # Canonical station spelling aliases across v1/v2 templates & station files:
    text = text.replace("SAAPADE", "SAPADE").replace("SHAPADE", "SAPADE")
    text = text.replace("SAGAMU", "SAGAM")
    text = text.replace("IGBOBO", "IGBOGBO")
    text = text.replace("ALLEGI", "ALEGI")
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _parenthetical_station_text(match: re.Match[str]) -> str:
    inner = match.group(1).strip()
    if re.search(r"[A-Z]", inner):
        return f" {inner} "
    return " "


def _station_match_score(source_key: str, station_key: str) -> float:
    if not source_key or not station_key:
        return 0.0
    source_tokens = set(source_key.split())
    station_tokens = set(station_key.split())
    overlap = len(source_tokens & station_tokens) / max(len(source_tokens | station_tokens), 1)
    ratio = SequenceMatcher(None, source_key, station_key).ratio()
    substring_bonus = 0.25 if source_key in station_key or station_key in source_key else 0.0
    first_token_bonus = 0.25 if (source_tokens and station_tokens and source_key.split()[0] == station_key.split()[0]) else 0.0
    return max(overlap, ratio) + substring_bonus + first_token_bonus


def _resolve_tank_columns(block_tanks: list[tuple[int, str]], source_tanks: set[str]) -> dict[str, int]:
    columns: dict[str, int] = {}
    used_cols: set[int] = set()

    for fuel in ("PMS", "AGO"):
        fuel_columns = [(col, tank) for col, tank in block_tanks if tank.startswith(fuel)]
        source_fuel_tanks = sorted(
            [tank for tank in source_tanks if tank.startswith(fuel)],
            key=lambda value: int(re.search(r"\d+", value).group(0)),
        )
        header_names = [tank for _, tank in fuel_columns]
        has_duplicate_headers = len(header_names) != len(set(header_names))
        missing_source_headers = any(tank not in header_names for tank in source_fuel_tanks)

        if source_fuel_tanks and len(fuel_columns) == len(source_fuel_tanks) and (has_duplicate_headers or missing_source_headers):
            for (col_idx, _), tank in zip(fuel_columns, source_fuel_tanks):
                columns[tank] = col_idx
                used_cols.add(col_idx)

    for col_idx, tank in block_tanks:
        if col_idx in used_cols or tank in columns:
            continue
        columns[tank] = col_idx

    unresolved_source_tanks = [tank for tank in _sort_tanks(source_tanks) if tank not in columns]
    if unresolved_source_tanks and len(block_tanks) == len(source_tanks):
        return {tank: col_idx for (col_idx, _), tank in zip(block_tanks, _sort_tanks(source_tanks))}
    return columns


def _sort_tanks(tanks: set[str]) -> list[str]:
    fuel_order = {"PMS": 0, "AGO": 1}
    def key(value: str) -> tuple[int, int, str]:
        match = re.match(r"([A-Z]+)(\d+)", value)
        if not match:
            return (99, 999, value)
        return (fuel_order.get(match.group(1), 99), int(match.group(2)), value)

    return sorted(tanks, key=key)
