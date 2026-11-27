"""POS Cashbook and Bank Statement reconciliation modules."""
import importlib
from .common import normalize_pos, cell_date_to_text, parse_money, find_report_blocks, choose_block
from . import cashbook_extractor as _cb_mod
from . import eod_extractor as _eod_mod
from .bank_loader import load_json_to_workbook, load_multiple_json_to_workbook, parse_records, infer_date

if not hasattr(_cb_mod, "extract_multiple_cashbook_loops"):
    _cb_mod = importlib.reload(_cb_mod)
if not hasattr(_eod_mod, "write_multiple_eod_to_workbook"):
    _eod_mod = importlib.reload(_eod_mod)

extract_cashbook_loop = _cb_mod.extract_cashbook_loop
extract_multiple_cashbook_loops = _cb_mod.extract_multiple_cashbook_loops
find_cashbook_blocks = _cb_mod.find_cashbook_blocks
write_eod_to_workbook = _eod_mod.write_eod_to_workbook
write_multiple_eod_to_workbook = _eod_mod.write_multiple_eod_to_workbook
extract_eod_source = _eod_mod.extract_eod_source

__all__ = [
    "normalize_pos",
    "cell_date_to_text",
    "parse_money",
    "find_report_blocks",
    "choose_block",
    "extract_cashbook_loop",
    "extract_multiple_cashbook_loops",
    "find_cashbook_blocks",
    "write_eod_to_workbook",
    "write_multiple_eod_to_workbook",
    "extract_eod_source",
    "load_json_to_workbook",
    "load_multiple_json_to_workbook",
    "parse_records",
    "infer_date",
]
