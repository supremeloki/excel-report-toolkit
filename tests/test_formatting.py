import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pytest
from openpyxl import Workbook

from report_toolkit.core import Aggregation, ColumnSpec, ReportConfig
from report_toolkit.formatting import HEADER_ROW, build_sheet, write_group_totals
from report_toolkit.models import ColumnMismatchError


def _config(**kwargs) -> ReportConfig:
    defaults = dict(
        title="Sales",
        columns=[
            ColumnSpec("Region", "region"),
            ColumnSpec("Revenue", "revenue_usd", number_format="#,##0.00"),
        ],
        aggregations=[Aggregation("revenue_usd", "sum")],
        group_by="region",
    )
    defaults.update(kwargs)
    return ReportConfig(**defaults)


def test_sheet_has_title_header_and_freeze():
    config = _config()
    workbook = Workbook()
    build_sheet(workbook, config, {"north": [{"region": "north", "revenue_usd": 10}]})
    sheet = workbook.active

    assert sheet.title == "Sales"
    assert sheet.cell(row=1, column=1).value == "Sales"
    assert sheet.cell(row=HEADER_ROW, column=1).value == "Region"
    assert sheet.cell(row=HEADER_ROW, column=2).value == "Revenue"
    assert sheet.freeze_panes == f"A{HEADER_ROW + 1}"
    assert sheet.auto_filter.ref is not None


def test_sheet_writes_a_total_per_group():
    config = _config()
    workbook = Workbook()
    build_sheet(
        workbook,
        config,
        {
            "north": [{"region": "north", "revenue_usd": 10}, {"region": "north", "revenue_usd": 5}],
            "south": [{"region": "south", "revenue_usd": 7}],
        },
    )
    values = [cell.value for row in workbook.active.iter_rows() for cell in row]

    assert 15 in values
    assert 7 in values
    assert any(isinstance(value, str) and "Total" in value for value in values)


def test_total_row_applies_number_format():
    config = _config(group_by=None)
    workbook = Workbook()
    build_sheet(workbook, config, {"__all__": [{"region": "north", "revenue_usd": 12.5}]})
    sheet = workbook.active
    totals_row = HEADER_ROW + 2

    assert sheet.cell(row=totals_row, column=2).value == 12.5
    assert sheet.cell(row=totals_row, column=2).number_format == "#,##0.00"


def test_missing_aggregation_column_is_rejected():
    config = _config(aggregations=[Aggregation("ghost", "sum")])
    workbook = Workbook()
    with pytest.raises(ColumnMismatchError):
        build_sheet(workbook, config, {"north": [{"region": "north", "revenue_usd": 1}]})


def test_total_writer_returns_the_next_row():
    config = _config(group_by=None)
    workbook = Workbook()
    sheet = workbook.active
    next_row = write_group_totals(sheet, config, [{"revenue_usd": 3}], "__all__", 10)
    assert next_row == 11
