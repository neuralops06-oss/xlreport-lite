"""Tests for the lite edition. Run:  pytest -v"""

import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from xlreport_lite import DataTable, Report  # noqa: E402

ROWS = [
    {"name": "Widget", "amount": 19.99},
    {"name": "Gadget", "amount": 5.0},
]


def test_styled_sheet_structure(tmp_path):
    out = tmp_path / "s.xlsx"
    Report.from_records(ROWS).save(out)
    wb = load_workbook(out)
    ws = wb["Data"]
    assert ws["A1"].value == "name"
    assert ws.max_row == 3
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref is not None


def test_csv_roundtrip(tmp_path):
    src = tmp_path / "in.csv"
    src.write_text("a;b\n1;x\n2;y\n", encoding="utf-8")
    out = tmp_path / "out.xlsx"
    Report.from_csv(src, delimiter=";").save(out)
    assert load_workbook(out)["Data"].max_row == 3


def test_numeric_inference():
    table = DataTable.from_records(ROWS)
    assert table.is_numeric("amount") and not table.is_numeric("name")


@pytest.mark.parametrize("method", ["kpi", "chart", "data_bars", "theme"])
def test_full_edition_features_point_to_upgrade(method):
    report = Report.from_records(ROWS)
    with pytest.raises(NotImplementedError, match="full xlreport toolkit"):
        getattr(report, method)("x")
