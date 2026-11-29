"""The public entry point: read the sources, group, style and save."""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

from openpyxl import Workbook

from .formatting import build_sheet, write_group_totals
from .models import (
    Aggregation,
    ColumnMismatchError,
    ColumnSpec,
    ReportConfig,
    ReportError,
    SourceNotFoundError,
)
from .readers import apply_filter, group_records, normalize_value, read_rows

logger = logging.getLogger(__name__)

# Old private names, kept so existing imports keep working.
_read_rows = read_rows
_normalize_value = normalize_value
_apply_filter = apply_filter
_group_records = group_records
_build_sheet = build_sheet
_write_group_totals = write_group_totals


def build_report(config: ReportConfig, sources: list[Path], output_path: Path) -> Path:
    """Merge ``sources`` into one formatted workbook at ``output_path``."""
    records: list[dict[str, Any]] = []
    for source in sources:
        records.extend(read_rows(source))
    records = apply_filter(records, config.filter_predicate)
    if not records:
        raise ReportError("no data rows after filtering")

    groups = group_records(records, config)
    workbook = Workbook()
    build_sheet(workbook, config, groups)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    logger.info("report written to %s (%d rows)", output_path, len(records))
    return output_path


__all__ = [
    "Aggregation",
    "ColumnMismatchError",
    "ColumnSpec",
    "ReportConfig",
    "ReportError",
    "SourceNotFoundError",
    "build_report",
]
