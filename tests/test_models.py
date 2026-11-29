import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import pytest

from report_toolkit.core import Aggregation, ColumnSpec, ReportConfig
from report_toolkit.models import ColumnMismatchError, ReportError, SourceNotFoundError


def test_aggregation_sum():
    assert Aggregation("revenue", "sum").compute([1.5, 2.5]) == 4.0


def test_aggregation_avg():
    assert Aggregation("revenue", "avg").compute([10, 30]) == 20.0


def test_aggregation_min_max():
    assert Aggregation("revenue", "min").compute([5, 1, 9]) == 1
    assert Aggregation("revenue", "max").compute([5, 1, 9]) == 9


def test_aggregation_empty_values():
    assert Aggregation("revenue", "sum").compute([]) == 0.0
    assert Aggregation("revenue", "avg").compute([]) == 0.0


def test_unsupported_aggregation_is_rejected():
    with pytest.raises(ReportError, match="unsupported aggregation"):
        Aggregation("revenue", "median").compute([1, 2])


def test_column_spec_defaults():
    spec = ColumnSpec(name="Region", source_header="region")
    assert spec.width == 14
    assert spec.number_format is None


def test_report_config_defaults():
    config = ReportConfig(title="T", columns=[ColumnSpec("A", "a")])
    assert config.aggregations == []
    assert config.group_by is None
    assert config.filter_predicate is None


def test_error_hierarchy():
    assert issubclass(SourceNotFoundError, ReportError)
    assert issubclass(ColumnMismatchError, ReportError)
