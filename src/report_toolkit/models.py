"""Types and errors shared by the reader, the formatter and the CLI."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


class ReportError(Exception):
    """Base error for everything that can go wrong while building a report."""


class SourceNotFoundError(ReportError):
    """The source workbook does not exist on disk."""


class ColumnMismatchError(ReportError):
    """A column named in the configuration is missing from the report layout."""


@dataclass(frozen=True)
class ColumnSpec:
    """One output column: its title, the source header it reads and its width."""

    name: str
    source_header: str
    width: int = 14
    number_format: str | None = None


@dataclass(frozen=True)
class Aggregation:
    """A single total row value, for example ``sum`` over ``revenue_usd``."""

    column: str
    function: str
    label: str = "Total"

    def compute(self, values: list[float]) -> float:
        if not values:
            return 0.0
        if self.function == "sum":
            return sum(values)
        if self.function == "avg":
            return sum(values) / len(values)
        if self.function == "min":
            return min(values)
        if self.function == "max":
            return max(values)
        raise ReportError(f"unsupported aggregation: {self.function}")


@dataclass
class ReportConfig:
    """Everything the builder needs: layout, grouping, totals and a filter."""

    title: str
    columns: list[ColumnSpec]
    aggregations: list[Aggregation] = field(default_factory=list)
    group_by: str | None = None
    filter_predicate: Any = None


__all__ = [
    "Aggregation",
    "ColumnMismatchError",
    "ColumnSpec",
    "ReportConfig",
    "ReportError",
    "SourceNotFoundError",
]
