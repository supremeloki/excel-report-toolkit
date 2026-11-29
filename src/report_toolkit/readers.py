"""Reading source workbooks into plain dictionaries."""

from __future__ import annotations

import logging
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .models import ReportConfig, SourceNotFoundError

logger = logging.getLogger(__name__)


def read_rows(path: Path) -> list[dict[str, Any]]:
    """Read the active sheet of one workbook, using the first row as headers.

    Fully empty rows are skipped so a trailing blank line does not turn into a
    record full of ``None`` values.
    """
    if not path.exists():
        raise SourceNotFoundError(f"source file not found: {path}")
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheet = workbook.active
    headers: list[str] | None = None
    records: list[dict[str, Any]] = []
    for row in sheet.iter_rows(values_only=True):
        if headers is None:
            headers = [str(cell).strip() if cell is not None else "" for cell in row]
            continue
        if all(cell is None for cell in row):
            continue
        records.append(dict(zip(headers, row)))
    workbook.close()
    logger.info("loaded %d rows from %s", len(records), path.name)
    return records


def normalize_value(value: Any) -> Any:
    """Turn dates into ISO strings so Excel does not reformat them."""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value


def apply_filter(records: list[dict[str, Any]], predicate: Any) -> list[dict[str, Any]]:
    if predicate is None:
        return records
    return [record for record in records if predicate(record)]


def group_records(records: list[dict[str, Any]], config: ReportConfig) -> dict[Any, list[dict[str, Any]]]:
    """Group records by ``config.group_by``, or into a single bucket."""
    if config.group_by is None:
        return {"__all__": records}
    groups: dict[Any, list[dict[str, Any]]] = {}
    for record in records:
        groups.setdefault(record.get(config.group_by), []).append(record)
    return groups


__all__ = ["apply_filter", "group_records", "normalize_value", "read_rows"]
