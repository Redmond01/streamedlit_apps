from __future__ import annotations

from dataclasses import dataclass
from typing import Any


class ConfigError(ValueError):
    """Raised when configuration validation fails."""
    pass


@dataclass(frozen=True)
class GearConfig:
    gear_sheet_name: str = "Sheet1"
    header_row_for_tanks: int | None = None
    sales_meter_row: int | None = None
    sales_dipping_row: int | None = None
    actual_gear_row: int | None = None
    expected_gear_row: int | None = None
    gear_percent_row: int | None = None
    average_gear_row: int | None = None
    previous_average_gear_row: int | None = None
    protected_last_columns_count: int | None = None
    source_sheet_index: int = -1
    split_by_region: bool = False

    def has_explicit_target_rows(self) -> bool:
        """Returns True when all 6 target block row indices were explicitly provided."""
        return all(
            r is not None
            for r in (
                self.sales_meter_row,
                self.sales_dipping_row,
                self.actual_gear_row,
                self.expected_gear_row,
                self.gear_percent_row,
                self.average_gear_row,
            )
        )

    def validate(self) -> None:
        explicit_rows = [
            r
            for r in (
                self.sales_meter_row,
                self.sales_dipping_row,
                self.actual_gear_row,
                self.expected_gear_row,
                self.gear_percent_row,
                self.average_gear_row,
                self.previous_average_gear_row,
            )
            if r is not None
        ]
        if len(explicit_rows) != len(set(explicit_rows)):
            raise ConfigError("Destination row numbers must all be unique.")
        for row in explicit_rows:
            if row < 1:
                raise ConfigError(f"Row numbers must be >= 1 (got {row}).")
        if self.header_row_for_tanks is not None and self.header_row_for_tanks < 1:
            raise ConfigError(f"Header row for tanks must be >= 1 (got {self.header_row_for_tanks}).")
        if self.protected_last_columns_count is not None and self.protected_last_columns_count < 0:
            raise ConfigError("Protected columns count cannot be negative.")
