from __future__ import annotations

import importlib

from . import config as _cfg_mod
from . import extractors as _ext_mod
from . import matcher as _mat_mod
from . import regional_splitter as _reg_mod
from . import engine as _eng_mod

if not hasattr(_eng_mod.SalesBatchResult, "all_output_paths"):
    _cfg_mod = importlib.reload(_cfg_mod)
    _ext_mod = importlib.reload(_ext_mod)
    _mat_mod = importlib.reload(_mat_mod)
    _reg_mod = importlib.reload(_reg_mod)
    _eng_mod = importlib.reload(_eng_mod)

ConfigError = _cfg_mod.ConfigError
SalesConfig = _cfg_mod.SalesConfig
DailySalesRecord = _ext_mod.DailySalesRecord
extract_station_sales_records = _ext_mod.extract_station_sales_records
SalesBatchResult = _eng_mod.SalesBatchResult
process_sales_batch = _eng_mod.process_sales_batch
repair_v2_sheet_formulas = _eng_mod.repair_v2_sheet_formulas
detect_header_row = _mat_mod.detect_header_row
detect_template_version = _mat_mod.detect_template_version
generate_regional_workbooks = _reg_mod.generate_regional_workbooks

__all__ = [
    "ConfigError",
    "DailySalesRecord",
    "SalesBatchResult",
    "SalesConfig",
    "detect_header_row",
    "detect_template_version",
    "extract_station_sales_records",
    "generate_regional_workbooks",
    "process_sales_batch",
    "repair_v2_sheet_formulas",
]
