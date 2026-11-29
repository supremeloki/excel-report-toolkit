import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pytest
from openpyxl import Workbook, load_workbook

from report_toolkit.core import Aggregation, ColumnSpec, ReportConfig, ReportError, build_report


def _source(path: Path, rows: list[tuple]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["region", "product", "revenue_usd"])
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)
    return path


def _config(**kwargs) -> ReportConfig:
    defaults = dict(
        title="Q3",
        columns=[
            ColumnSpec("Region", "region"),
            ColumnSpec("Product", "product"),
            ColumnSpec("Revenue", "revenue_usd", number_format="#,##0.00"),
        ],
    )
    defaults.update(kwargs)
    return ReportConfig(**defaults)


def test_report_merges_several_sources(tmp_path: Path):
    first = _source(tmp_path / "a.xlsx", [("north", "widget", 10)])
    second = _source(tmp_path / "b.xlsx", [("south", "gadget", 20)])

    output = build_report(_config(), [first, second], tmp_path / "out.xlsx")

    values = [cell.value for row in load_workbook(output).active.iter_rows() for cell in row]
    assert "north" in values
    assert "south" in values


def test_report_without_grouping_writes_one_total(tmp_path: Path):
    source = _source(tmp_path / "a.xlsx", [("north", "widget", 10), ("south", "gadget", 20)])
    config = _config(aggregations=[Aggregation("revenue_usd", "sum")])

    output = build_report(config, [source], tmp_path / "total.xlsx")

    values = [cell.value for row in load_workbook(output).active.iter_rows() for cell in row]
    assert 30 in values


def test_filter_that_keeps_nothing_is_an_error(tmp_path: Path):
    source = _source(tmp_path / "a.xlsx", [("north", "widget", 10)])
    config = _config(filter_predicate=lambda row: row["region"] == "south")

    with pytest.raises(ReportError, match="no data rows"):
        build_report(config, [source], tmp_path / "empty.xlsx")


def test_filter_keeps_matching_rows(tmp_path: Path):
    source = _source(tmp_path / "a.xlsx", [("north", "widget", 10), ("south", "gadget", 20)])
    config = _config(filter_predicate=lambda row: row["region"] == "south")

    output = build_report(config, [source], tmp_path / "filtered.xlsx")
    values = [cell.value for row in load_workbook(output).active.iter_rows() for cell in row]

    assert "south" in values
    assert "north" not in values


def test_output_directory_is_created(tmp_path: Path):
    source = _source(tmp_path / "a.xlsx", [("north", "widget", 10)])
    output = build_report(_config(), [source], tmp_path / "deep" / "nested" / "out.xlsx")
    assert output.exists()
