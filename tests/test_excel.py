from __future__ import annotations

import sys
from pathlib import Path

import pytest
from pptx_core.excel import _display_format, analyze, find_blocks
from pptx_core.models import ChartAdapter
from pptx_core.validator import chart_problems

from tests.conftest import ROOT

sys.path.insert(0, str(ROOT / "tools"))
import make_sample_excel


@pytest.fixture(scope="module")
def result(tmp_path_factory) -> dict:
    path = make_sample_excel.make(tmp_path_factory.mktemp("xl") / "sales.xlsx")
    return analyze(path)


def _blocks(result: dict, sheet: str) -> list[dict]:
    return next(s for s in result["sheets"] if s["name"] == sheet)["blocks"]


def test_period_block_scaled_and_units_separated(result):
    b = _blocks(result, "Revenue")[0]
    chart = b["suggested_chart"]
    assert chart["type"] == "column" and list(chart["series"]) == ["Revenue"]
    assert chart["number_format"] == '$#,##0.0,,"M"'
    assert "Gross margin" in b["other_series"]
    assert b["stats"]["Revenue"]["last_period_change"].endswith("+11.4%")
    assert b["stats"]["Gross margin"]["max"].endswith("(39.2%)")


def test_total_row_excluded_from_chart_but_in_table(result):
    b = _blocks(result, "Revenue")[1]
    assert b["suggested_chart"]["categories"] == ["EMEA", "APJ", "Americas"]
    assert b["table"]["rows"][-1][0] == "Total" and b["table"]["total_row"] is True
    assert b["table"]["rows"][0][1] == "2.1M"


def test_monthly_trend_is_line(result):
    chart = _blocks(result, "Monthly")[0]["suggested_chart"]
    assert chart["type"] == "line" and chart["categories"][0] == "Oct 2025"


def test_share_is_doughnut_and_bridge_is_waterfall(result):
    mix = _blocks(result, "Mix")[0]["suggested_chart"]
    assert mix["type"] == "doughnut" and mix["number_format"] == "0%"
    wf = _blocks(result, "Bridge")[0]["suggested_chart"]
    assert wf["type"] == "waterfall" and wf["totals"] == [0, 4]


def test_all_suggestions_are_valid_chart_specs(result):
    specs = [b["suggested_chart"] for s in result["sheets"] for b in s["blocks"] if "suggested_chart" in b]
    specs += [c["spec"] for c in result["excel_charts"]]
    for spec in specs:
        chart = ChartAdapter.validate_python(spec)
        assert chart_problems(chart) == [], spec


def test_existing_excel_charts_converted(result):
    by_sheet = {c["sheet"]: c["spec"] for c in result["excel_charts"]}
    assert by_sheet["Revenue"]["type"] == "column" and by_sheet["Revenue"]["title"] == "Quarterly revenue"
    assert by_sheet["Monthly"]["type"] == "line" and set(by_sheet["Monthly"]["series"]) == {"Orders", "Returns"}
    assert by_sheet["Mix"]["type"] == "pie" and by_sheet["Mix"]["series"]["Revenue share"] == [0.55, 0.3, 0.15]


def test_csv(tmp_path: Path):
    p = tmp_path / "d.csv"
    p.write_text(
        "Product,Units\nAlpha widget premium edition,120\nBeta enterprise bundle,80\nGamma starter pack,200\n",
        encoding="utf-8",
    )
    b = analyze(p)["sheets"][0]["blocks"][0]
    assert b["suggested_chart"]["type"] == "bar"  # long labels -> bar, sorted descending
    assert b["suggested_chart"]["categories"][0] == "Gamma starter pack"


def test_find_blocks_split_on_blank_rows():
    rows = [["A", "B"], ["x", 1], ["y", 2], [], ["C", "D"], ["z", 3], ["w", 4]]
    assert len(find_blocks(rows)) == 2


def test_display_format():
    assert _display_format("$#,##0", 4_900_000) == '$#,##0.0,,"M"'
    assert _display_format("0%", 0.5) == "0%"
    assert _display_format(None, 50) is None
