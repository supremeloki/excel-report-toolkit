"""Writing the styled report sheet."""

from __future__ import annotations

from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import ColumnMismatchError, ReportConfig
from .readers import normalize_value

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=11)
TOTAL_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
THIN_BORDER = Border(*[Side(style="thin", color="B0B0B0")] * 4)

HEADER_ROW = 3


def build_sheet(workbook: Workbook, config: ReportConfig, groups: dict[Any, list[dict[str, Any]]]) -> None:
    """Write the title, header, grouped rows and totals into the active sheet."""
    sheet = workbook.active
    sheet.title = config.title[:31]

    sheet.cell(row=1, column=1, value=config.title).font = Font(bold=True, size=14)
    for col_index, spec in enumerate(config.columns, start=1):
        cell = sheet.cell(row=HEADER_ROW, column=col_index, value=spec.name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER
        sheet.column_dimensions[get_column_letter(col_index)].width = spec.width

    current_row = HEADER_ROW + 1
    for group_key, records in sorted(groups.items(), key=lambda kv: str(kv[0])):
        for record in records:
            for col_index, spec in enumerate(config.columns, start=1):
                raw = record.get(spec.source_header)
                cell = sheet.cell(row=current_row, column=col_index, value=normalize_value(raw))
                cell.border = THIN_BORDER
                if spec.number_format and isinstance(raw, (int, float)):
                    cell.number_format = spec.number_format
            current_row += 1
        if config.group_by is not None:
            current_row = write_group_totals(sheet, config, records, group_key, current_row)

    if config.group_by is None and config.aggregations:
        current_row = write_group_totals(sheet, config, records, "__all__", current_row)

    sheet.freeze_panes = f"A{HEADER_ROW + 1}"
    sheet.auto_filter.ref = (
        f"A{HEADER_ROW}:{get_column_letter(len(config.columns))}{current_row - 1}"
    )


def write_group_totals(
    sheet: Any,
    config: ReportConfig,
    records: list[dict[str, Any]],
    group_key: Any,
    row: int,
) -> int:
    """Write one bold total row and return the next free row number."""
    if not config.aggregations:
        return row
    label = f"{config.aggregations[0].label} — {group_key}"
    label_cell = sheet.cell(row=row, column=1, value=label)
    label_cell.font = Font(bold=True)
    label_cell.fill = TOTAL_FILL
    for aggregation in config.aggregations:
        col_index = next(
            (
                index
                for index, spec in enumerate(config.columns, start=1)
                if spec.source_header == aggregation.column
            ),
            None,
        )
        if col_index is None:
            raise ColumnMismatchError(f"aggregation column missing: {aggregation.column}")
        values = [float(record.get(aggregation.column, 0) or 0) for record in records]
        cell = sheet.cell(row=row, column=col_index, value=aggregation.compute(values))
        spec = config.columns[col_index - 1]
        cell.number_format = spec.number_format or "#,##0.00"
        cell.font = Font(bold=True)
        cell.fill = TOTAL_FILL
        cell.border = THIN_BORDER
    return row + 1


__all__ = ["HEADER_ROW", "build_sheet", "write_group_totals"]
