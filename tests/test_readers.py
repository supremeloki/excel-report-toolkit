import sys
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pytest
from openpyxl import Workbook

from report_toolkit.core import ColumnSpec, ReportConfig
from report_toolkit.models import SourceNotFoundError
from report_toolkit.readers import apply_filter, group_records, normalize_value, read_rows


def _workbook(path: Path, rows: list[tuple]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["region", "product", "revenue_usd"])
    for row in rows:
        sheet.append(list(row))
    workbook.save(path)
    return path


def test_read_rows_uses_the_first_row_as_headers(tmp_path: Path):
    source = _workbook(tmp_path / "s.xlsx", [("north", "widget", 120.5)])
    assert read_rows(source) == [{"region": "north", "product": "widget", "revenue_usd": 120.5}]


def test_read_rows_skips_blank_rows(tmp_path: Path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(["region", "product"])
    sheet.append(["north", "widget"])
    sheet.append([None, None])
    sheet.append(["south", "gadget"])
    path = tmp_path / "blank.xlsx"
    workbook.save(path)

    assert [row["region"] for row in read_rows(path)] == ["north", "south"]


def test_read_rows_missing_file(tmp_path: Path):
    with pytest.raises(SourceNotFoundError):
        read_rows(tmp_path / "ghost.xlsx")


def test_normalize_value_dates():
    assert normalize_value(datetime(2024, 5, 1, 12, 30)) == "2024-05-01"
    assert normalize_value(date(2024, 5, 1)) == "2024-05-01"
    assert normalize_value(120.5) == 120.5
    assert normalize_value("north") == "north"
    assert normalize_value(None) is None


def test_apply_filter_without_predicate():
    records = [{"a": 1}]
    assert apply_filter(records, None) is records


def test_apply_filter_with_predicate():
    records = [{"a": 1}, {"a": 5}]
    assert apply_filter(records, lambda row: row["a"] > 2) == [{"a": 5}]


def test_group_records_single_bucket():
    records = [{"a": 1}, {"a": 2}]
    config = ReportConfig(title="T", columns=[ColumnSpec("A", "a")])
    assert group_records(records, config) == {"__all__": records}


def test_group_records_by_key():
    records = [{"region": "north"}, {"region": "south"}, {"region": "north"}]
    config = ReportConfig(title="T", columns=[ColumnSpec("R", "region")], group_by="region")
    groups = group_records(records, config)
    assert len(groups["north"]) == 2
    assert len(groups["south"]) == 1
