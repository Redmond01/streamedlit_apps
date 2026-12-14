from __future__ import annotations

import ast
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
import logging
import re
from typing import Any

from openpyxl.utils import column_index_from_string
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

from core.gear.utils import parse_number
from .config import SalesConfig

logger = logging.getLogger(__name__)

DATE_REGEX = re.compile(r"(\d{4}[-/]\d{1,2}[-/]\d{1,2})|(\d{1,2}[-/]\d{1,2}[-/]\d{2,4})")
CELL_REF_RE = re.compile(r"\b([A-Z]{1,3})(\d{1,4})\b")
RANGE_REF_RE = re.compile(r"^\s*([A-Z]{1,3})(\d{1,4})\s*:\s*([A-Z]{1,3})(\d{1,4})\s*$")


@dataclass(frozen=True)
class DailySalesRecord:
    station_file: str
    sheet_name: str
    date: date
    pms: Decimal | None
    ago: Decimal | None
    lpg: Decimal | None
    cng: Decimal | None = None


MONTH_NAME_TO_INT: dict[str, int] = {
    "JANUARY": 1, "JAN": 1,
    "FEBRUARY": 2, "FEB": 2,
    "MARCH": 3, "MAR": 3,
    "APRIL": 4, "APR": 4,
    "MAY": 5,
    "JUNE": 6, "JUN": 6,
    "JULY": 7, "JUL": 7,
    "AUGUST": 8, "AUG": 8,
    "SEPTEMBER": 9, "SEP": 9, "SEPT": 9,
    "OCTOBER": 10, "OCT": 10,
    "NOVEMBER": 11, "NOV": 11,
    "DECEMBER": 12, "DEC": 12,
}


def resolve_inverted_date(
    d: date,
    filename: str | None = None,
    target_date: date | None = None,
    expected_month: int | None = None,
) -> date:
    """Detects and corrects dates where Day and Month were inverted by Excel.

    For example, typing '01/10/2026' into a sheet with mm-dd-yy format causes Excel
    to store it as 2026-01-10 (Jan 10) instead of 2026-10-01 (Oct 1).
    """
    if not isinstance(d, date):
        return d

    # 1. Exact match with target_date when day & month are swapped
    if target_date and d.year == target_date.year:
        if d.day == target_date.month and d.month == target_date.day:
            return target_date

    # 2. Determine target month from expected_month or filename
    inferred_month = expected_month
    if inferred_month is None and target_date:
        inferred_month = target_date.month
    if inferred_month is None and filename:
        fn_upper = filename.upper()
        for mname, mnum in MONTH_NAME_TO_INT.items():
            if re.search(r"\b" + mname + r"\b", fn_upper):
                inferred_month = mnum
                break

    # 3. If date's month does not match inferred month, but day does, swap them
    if inferred_month and d.month != inferred_month:
        if d.day == inferred_month and 1 <= d.month <= 12:
            try:
                corrected = date(d.year, d.day, d.month)
                logger.info(
                    "Corrected inverted date from %s to %s (inferred month: %d, file: %s)",
                    d, corrected, inferred_month, filename
                )
                return corrected
            except ValueError:
                pass

    return d


def extract_date_from_sheet(
    sheet: Worksheet,
    filename: str | None = None,
    target_date: date | None = None,
    expected_month: int | None = None,
) -> date | None:
    """Extracts calendar date from daily station worksheet, resolving inverted dates."""
    max_r = min(sheet.max_row or 10, 8)
    max_c = min(sheet.max_column or 15, 12)

    raw_date: date | None = None

    # Pass 1: Direct datetime/date objects in top rows
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            val = sheet.cell(r, c).value
            if isinstance(val, (datetime, date)):
                raw_date = val.date() if isinstance(val, datetime) else val
                break
        if raw_date:
            break

    # Pass 2: Look for 'DATE' label
    if not raw_date:
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                val = str(sheet.cell(r, c).value or "").strip().upper()
                if val in {"DATE", "DATE:", "TRANS DATE", "TRANS DATE:"}:
                    for check_cell in [
                        sheet.cell(r, c + 1).value,
                        sheet.cell(r + 1, c).value,
                        sheet.cell(r, c + 2).value,
                    ]:
                        if isinstance(check_cell, (datetime, date)):
                            raw_date = check_cell.date() if isinstance(check_cell, datetime) else check_cell
                            break
                        if isinstance(check_cell, str):
                            parsed = _parse_date_str(check_cell)
                            if parsed:
                                raw_date = parsed
                                break
                    if raw_date:
                        break
            if raw_date:
                break

    # Pass 3: Regex string matching across top cells
    if not raw_date:
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                val = sheet.cell(r, c).value
                if isinstance(val, str):
                    parsed = _parse_date_str(val)
                    if parsed:
                        raw_date = parsed
                        break
            if raw_date:
                break

    # Pass 4: Fallback to sheet title
    if not raw_date:
        raw_date = _parse_date_str(sheet.title)

    if raw_date:
        return resolve_inverted_date(
            raw_date,
            filename=filename,
            target_date=target_date,
            expected_month=expected_month,
        )

    return None


def _parse_date_str(text: str) -> date | None:
    if not text:
        return None
    match = DATE_REGEX.search(text.strip())
    if not match:
        return None
    cleaned = match.group(0).replace("/", "-")
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d-%m-%y", "%m-%d-%Y"):
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue
    return None


def _normalize_product_label(raw_label: Any) -> str | None:
    """Normalizes summary block product labels ('PMS', 'AGO', 'LPG', 'CNG', 'CNG SCM') to canonical keys."""
    if raw_label is None:
        return None
    label = str(raw_label).strip().upper()
    if label in {"PMS", "AGO", "LPG", "CNG"}:
        return label
    if label in {"TOTAL CNG", "TOTAL SCM", "TOTAL CNG SCM"}:
        return "CNG"
    if label.startswith("CNG ") or label.startswith("CNG("):
        # e.g. 'CNG SCM', 'CNG (SCM)', 'CNG KG', 'CNG SALES'
        return "CNG"
    return None


def _safe_eval_arithmetic(expr: str) -> float | None:
    """Safely evaluates pure numeric arithmetic expressions (+, -, *, /, parentheses) via Python AST."""
    try:
        tree = ast.parse(expr, mode="eval")
    except SyntaxError:
        return None

    def _eval_node(node: ast.AST) -> float:
        if isinstance(node, ast.Expression):
            return _eval_node(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, ast.UnaryOp):
            operand = _eval_node(node.operand)
            if isinstance(node.op, ast.UAdd):
                return +operand
            if isinstance(node.op, ast.USub):
                return -operand
            raise ValueError("Unsupported unary operator")
        if isinstance(node, ast.BinOp):
            left = _eval_node(node.left)
            right = _eval_node(node.right)
            if isinstance(node.op, ast.Add):
                return left + right
            if isinstance(node.op, ast.Sub):
                return left - right
            if isinstance(node.op, ast.Mult):
                return left * right
            if isinstance(node.op, ast.Div):
                return left / right if right != 0 else 0.0
            raise ValueError("Unsupported binary operator")
        raise ValueError("Unsupported AST node")

    try:
        return _eval_node(tree)
    except Exception:
        return None


def _split_top_level_args(arg_str: str) -> list[str]:
    parts: list[str] = []
    depth = 0
    current: list[str] = []
    for ch in arg_str:
        if ch == "(":
            depth += 1
            current.append(ch)
        elif ch == ")":
            depth -= 1
            current.append(ch)
        elif ch == "," and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(ch)
    if current:
        parts.append("".join(current))
    return parts


def _eval_cell_float(
    ws_formula: Worksheet,
    row: int,
    col: int,
    ws_data: Worksheet | None,
    visited: set[tuple[int, int]],
) -> float:
    if (row, col) in visited:
        return 0.0

    if ws_data is not None:
        cached = ws_data.cell(row, col).value
        if cached is not None and not (isinstance(cached, str) and cached.strip().startswith("=")):
            num = parse_number(cached)
            if num is not None:
                return float(num)

    raw = ws_formula.cell(row, col).value
    if raw is None:
        return 0.0
    if isinstance(raw, (int, float)):
        return float(raw)
    if isinstance(raw, str):
        stripped = raw.strip()
        if not stripped:
            return 0.0
        if stripped.startswith("="):
            next_visited = visited | {(row, col)}
            res = _evaluate_formula_float(ws_formula, stripped, ws_data, next_visited)
            return res if res is not None else 0.0
        num = parse_number(stripped)
        return float(num) if num is not None else 0.0
    return 0.0


def _evaluate_formula_float(
    ws_formula: Worksheet,
    formula_str: str,
    ws_data: Worksheet | None = None,
    visited: set[tuple[int, int]] | None = None,
) -> float | None:
    """Recursively evaluates common Excel formulas (=SUM(...), +, -, *, /, cell refs, ranges)."""
    if visited is None:
        visited = set()

    expr = formula_str.strip()
    if expr.startswith("="):
        expr = expr[1:].strip()
    if not expr or "#" in expr:
        return None

    upper_expr = expr.upper()

    # Expand all SUM(...) calls (innermost or top-level)
    while "SUM(" in upper_expr:
        idx = upper_expr.find("SUM(")
        # Ensure SUM is not part of another function identifier
        if idx > 0 and upper_expr[idx - 1].isalpha():
            return None
        start_args = idx + 4
        depth = 1
        pos = start_args
        while pos < len(upper_expr) and depth > 0:
            if upper_expr[pos] == "(":
                depth += 1
            elif upper_expr[pos] == ")":
                depth -= 1
            pos += 1
        if depth != 0:
            return None

        inner = upper_expr[start_args : pos - 1]
        total = 0.0
        for arg in _split_top_level_args(inner):
            arg_clean = arg.strip()
            if not arg_clean:
                continue
            m_rng = RANGE_REF_RE.match(arg_clean)
            if m_rng:
                c1 = column_index_from_string(m_rng.group(1))
                r1 = int(m_rng.group(2))
                c2 = column_index_from_string(m_rng.group(3))
                r2 = int(m_rng.group(4))
                for rr in range(min(r1, r2), max(r1, r2) + 1):
                    for cc in range(min(c1, c2), max(c1, c2) + 1):
                        total += _eval_cell_float(ws_formula, rr, cc, ws_data, visited)
            else:
                sub_val = _evaluate_formula_float(ws_formula, arg_clean, ws_data, visited)
                if sub_val is None:
                    return None
                total += sub_val

        upper_expr = upper_expr[:idx] + f"({total})" + upper_expr[pos:]

    # Replace remaining single cell references (e.g. C5, AA12) with evaluated numbers
    def _replace_cell(match: re.Match[str]) -> str:
        col_idx = column_index_from_string(match.group(1))
        row_idx = int(match.group(2))
        val = _eval_cell_float(ws_formula, row_idx, col_idx, ws_data, visited)
        return f"({val})"

    arith_expr = CELL_REF_RE.sub(_replace_cell, upper_expr)
    return _safe_eval_arithmetic(arith_expr)


def _read_sales_cell_number(
    sheet: Worksheet,
    row: int,
    col: int,
    formula_sheet: Worksheet | None = None,
) -> Decimal | None:
    """Reads a numeric sales cell value, falling back to formula evaluation when cached values are missing."""
    raw_val = sheet.cell(row, col).value
    if raw_val is not None and not (isinstance(raw_val, str) and raw_val.strip().startswith("=")):
        parsed = parse_number(raw_val)
        if parsed is not None:
            return parsed

    f_ws = formula_sheet if formula_sheet is not None else sheet
    f_val = f_ws.cell(row, col).value
    if isinstance(f_val, str) and f_val.strip().startswith("="):
        evaluated = _evaluate_formula_float(f_ws, f_val, ws_data=sheet if formula_sheet is not None else None)
        if evaluated is not None:
            return Decimal(str(round(evaluated, 4)))

    if f_val is not None and not isinstance(f_val, str):
        return parse_number(f_val)
    return None


def _sheet_needs_formula_fallback(sheet: Worksheet) -> bool:
    """Detects if a data_only=True sheet has a SALES or TOTAL ARM block whose values are None (uncached formulas)."""
    max_r = min(sheet.max_row or 60, 60)
    max_c = min(sheet.max_column or 60, 60)
    for r in range(1, min(max_r + 1, 25)):
        for c in range(1, max_c + 1):
            val = str(sheet.cell(r, c).value or "").strip().upper()
            if val == "SALES":
                for offset in range(1, 5):
                    prod = _normalize_product_label(sheet.cell(r + offset, c).value)
                    if prod and sheet.cell(r + offset, c + 1).value is None:
                        return True
    # Also check CNG 'TOTAL ARM 1' row if 'SALES' block was missing/uncached
    for r in range(1, max_r + 1):
        for c in range(1, min(max_c + 1, 8)):
            val = str(sheet.cell(r, c).value or "").strip().upper()
            if val.startswith("TOTAL ARM ") and sheet.cell(r, c + 1).value is None:
                return True
    return False


def _is_cng_arm_sheet(sheet: Worksheet) -> bool:
    """Returns True if the worksheet uses the multi-arm CNG meter layout ('ARM 1 A' / 'TOTAL ARM 1')."""
    max_r = min(sheet.max_row or 20, 15)
    max_c = min(sheet.max_column or 10, 8)
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            val = str(sheet.cell(r, c).value or "").strip().upper()
            if val.startswith("TOTAL ARM ") or val in {"ARM 1 A", "ARM 1A"}:
                return True
    return False


def _extract_cng_from_arm_totals(
    sheet: Worksheet,
    formula_sheet: Worksheet | None = None,
) -> Decimal | None:
    """Fallback extractor for CNG 18-arm sheets: sums SCM totals next to every 'TOTAL ARM <N>' row."""
    max_r = min(sheet.max_row or 65, 65)
    max_c = min(sheet.max_column or 10, 8)
    total_scm = Decimal("0")
    found_arms = 0

    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            val = str(sheet.cell(r, c).value or "").strip().upper()
            if re.match(r"^TOTAL\s+ARM\s+\d+\b", val):
                arm_val = _read_sales_cell_number(sheet, r, c + 1, formula_sheet=formula_sheet)
                if arm_val is not None:
                    total_scm += arm_val
                    found_arms += 1
                break

    if found_arms == 0:
        return None
    return total_scm.quantize(Decimal("0.01"))


def _is_unworked_cng_arm_sheet(
    sheet: Worksheet,
    cng_val: Decimal | None,
    formula_sheet: Worksheet | None = None,
) -> bool:
    """Detects a freshly synced next-day CNG template sheet (0.00 SCM across all arms and 0 POS remittances)."""
    if cng_val is None or cng_val != Decimal("0"):
        return False
    if not _is_cng_arm_sheet(sheet):
        return False

    # Check if any POS remittance / cash / deposit exists in the bottom remittance block (rows 58..63)
    max_r = min(sheet.max_row or 65, 65)
    max_c = min(sheet.max_column or 30, 30)
    for r in range(58, max_r + 1):
        first_labels = " ".join(
            str(sheet.cell(r - 1, c).value or "").upper() for c in range(1, min(max_c + 1, 16))
        )
        if "SGR " in first_labels or "CASH/TRANSFER" in first_labels:
            for c in range(2, min(max_c + 1, 14)):
                hdr = str(sheet.cell(r - 1, c).value or "").strip().upper()
                if hdr in {"ADD UP", "AVAILABLE CASH"}:
                    continue
                num = _read_sales_cell_number(sheet, r, c, formula_sheet=formula_sheet)
                if num is not None and num > Decimal("0"):
                    return False
    return True


def extract_sales_from_sheet(
    sheet: Worksheet,
    formula_sheet: Worksheet | None = None,
) -> dict[str, Decimal]:
    """Extracts daily PMS, AGO, LPG, and CNG (SCM) sales volumes from station or CNG worksheets."""
    sales: dict[str, Decimal] = {}
    max_r = min(sheet.max_row or 30, 25)
    max_c = min(sheet.max_column or 60, 60)

    # Strategy 1: Scan for 'SALES' header column first for highest precision
    # Supports shifting summary columns (e.g. Col S on CNG Sheet1-4, Col T on CNG Sheet5-7, or further right)
    sales_header_col = None
    sales_header_row = None
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            val = str(sheet.cell(r, c).value or "").strip().upper()
            if val == "SALES":
                below_prods = {
                    _normalize_product_label(sheet.cell(r + offset, c).value)
                    for offset in range(1, 5)
                } - {None}
                if below_prods & {"PMS", "AGO", "LPG", "CNG"}:
                    sales_header_col = c
                    sales_header_row = r
                    break
        if sales_header_col:
            break

    if sales_header_col and sales_header_row:
        for r in range(sales_header_row + 1, min(sales_header_row + 9, max_r + 1)):
            raw_lbl = sheet.cell(r, sales_header_col).value
            raw_upper = str(raw_lbl or "").strip().upper()
            prod = _normalize_product_label(raw_lbl)
            if prod and prod not in sales:
                num = _read_sales_cell_number(sheet, r, sales_header_col + 1, formula_sheet=formula_sheet)
                if num is None and sheet.cell(r, sales_header_col + 1).value is None:
                    # Handle optional merged/blank spacer cell between label and value
                    num = _read_sales_cell_number(sheet, r, sales_header_col + 2, formula_sheet=formula_sheet)
                if num is not None:
                    sales[prod] = num
            elif raw_upper.startswith("TOTAL") or raw_upper in {"EXPENSES", "PRODUCTS RECEIVED"}:
                break

    # Strategy 2: Secondary scan for missing products across top summary area
    for product in ("PMS", "AGO", "LPG", "CNG"):
        if product in sales:
            continue
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                val = sheet.cell(r, c).value
                if isinstance(val, str) and _normalize_product_label(val) == product:
                    num = _read_sales_cell_number(sheet, r, c + 1, formula_sheet=formula_sheet)
                    if num is not None:
                        sales[product] = num
                        break
            if product in sales:
                break

    # Strategy 3: Dedicated 18-Arm CNG fallback ('TOTAL ARM 1' .. 'TOTAL ARM 18') if 'CNG SCM' summary box is missing/broken
    if "CNG" not in sales and _is_cng_arm_sheet(sheet):
        arm_sum = _extract_cng_from_arm_totals(sheet, formula_sheet=formula_sheet)
        if arm_sum is not None:
            sales["CNG"] = arm_sum

    return sales


def extract_station_sales_records(
    workbook: Workbook,
    filename: str,
    config: SalesConfig,
    expected_month: int | None = None,
    formula_workbook: Workbook | None = None,
) -> list[DailySalesRecord]:
    """Extracts daily sales records from a station workbook based on config sync mode."""
    visible_sheets = [s for s in workbook.worksheets if s.sheet_state != "hidden"]
    if not visible_sheets:
        return []

    target_sheets: list[Worksheet] = []

    if config.sync_mode == "latest":
        try:
            target_sheets = [visible_sheets[config.source_sheet_index]]
        except IndexError:
            target_sheets = [visible_sheets[-1]]
    elif config.sync_mode == "specific_date":
        for s in visible_sheets:
            d = extract_date_from_sheet(
                s,
                filename=filename,
                target_date=config.target_date,
                expected_month=expected_month,
            )
            if d and d == config.target_date:
                target_sheets.append(s)
        if not target_sheets:
            return []
    else:  # "all"
        target_sheets = visible_sheets

    records: list[DailySalesRecord] = []
    for ws in target_sheets:
        d = extract_date_from_sheet(
            ws,
            filename=filename,
            target_date=config.target_date,
            expected_month=expected_month,
        )
        if not d:
            logger.warning("Could not resolve date for sheet %s in %s", ws.title, filename)
            continue

        if config.sync_mode == "specific_date" and d != config.target_date:
            continue

        f_ws = formula_workbook[ws.title] if (formula_workbook is not None and ws.title in formula_workbook.sheetnames) else None
        sales_dict = extract_sales_from_sheet(ws, formula_sheet=f_ws)

        # In full-sync ('all') mode on multi-sheet CNG workbooks, skip a freshly synced unworked trailing template sheet
        if (
            config.sync_mode == "all"
            and len(target_sheets) > 1
            and ws is target_sheets[-1]
            and sales_dict.get("PMS") is None
            and sales_dict.get("AGO") is None
            and sales_dict.get("LPG") is None
            and _is_unworked_cng_arm_sheet(ws, sales_dict.get("CNG"), formula_sheet=f_ws)
        ):
            logger.info("Skipping unworked trailing synced CNG template sheet %s in %s", ws.title, filename)
            continue

        records.append(
            DailySalesRecord(
                station_file=filename,
                sheet_name=ws.title,
                date=d,
                pms=sales_dict.get("PMS"),
                ago=sales_dict.get("AGO"),
                lpg=sales_dict.get("LPG"),
                cng=sales_dict.get("CNG"),
            )
        )

    return records
