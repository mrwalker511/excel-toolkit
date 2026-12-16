"""Unit tests for the excel-toolkit command line (in-process)."""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl
import pytest

from excel_toolkit.cli import _drivers_arg, _json_arg, build_parser, main, render


def run(capsys, *argv: str) -> tuple[int, dict]:
    code = main(list(argv))
    out = capsys.readouterr().out.strip()
    assert len(out) < 8000
    return code, json.loads(out)


@pytest.fixture
def model(tmp_path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model"
    ws["A1"], ws["B1"] = "Price", 25
    ws["A2"], ws["B2"] = "Units", 100
    ws["A3"], ws["B3"] = "Revenue", "=B1*B2"
    ws["A4"], ws["B4"] = "Tax", "=B3*0.2"
    ws["A5"], ws["B5"] = "Net", "=B3-B4"
    path = tmp_path / "model.xlsx"
    wb.save(path)
    return path


def test_render_trims_long_lists_under_limit() -> None:
    text = render({"items": [{"i": i, "pad": "x" * 50} for i in range(1000)]})
    data = json.loads(text)
    assert len(text) < 8000
    assert data["truncated"] is True and 0 < len(data["items"]) < 1000


def test_render_leaves_small_results_alone() -> None:
    assert json.loads(render({"a": [1, 2]})) == {"a": [1, 2]}


def test_json_args(tmp_path: Path) -> None:
    f = tmp_path / "s.json"
    f.write_text('{"row_driver": "B1", "col_driver": "B2"}')
    assert _json_arg("@" + str(f)) == {"row_driver": "B1", "col_driver": "B2"}
    assert _drivers_arg("B1, B2") == ["B1", "B2"]
    assert _drivers_arg('[{"cell": "B1", "flex_pct": 0.2}]') == [{"cell": "B1", "flex_pct": 0.2}]
    with pytest.raises(ValueError):
        _json_arg("{not json")


def test_flags_must_be_spelled_in_full() -> None:
    with pytest.raises(SystemExit):
        build_parser().parse_args(["audit", "x.xlsx", "--max-issue", "3"])


def test_profile_and_audit(capsys, model: Path) -> None:
    code, prof = run(capsys, "profile", str(model))
    assert code == 0 and prof["sheets"][0]["name"] == "Model"
    code, report = run(capsys, "audit", str(model), "--recalc", "off")
    assert code == 0 and "counts_by_severity" in report


def test_scenarios_through_cli(capsys, model: Path) -> None:
    before = model.read_bytes()
    code, res = run(capsys, "build-scenarios", str(model), "--sheet", "Model", "--drivers", "B1,B2",
                    "--output-cell", "B5", "--sensitivity", '{"row_driver": "B1", "col_driver": "B2"}',
                    "--recalc", "off")
    assert code == 0, res
    assert Path(res["output_path"]).exists()
    assert model.read_bytes() == before


def test_errors_are_json(capsys, tmp_path: Path) -> None:
    code, err = run(capsys, "inspect-formula", str(tmp_path / "nope.xlsx"), "--sheet", "S", "--cell", "A1")
    assert code == 1 and set(err) == {"error", "type"}


def test_bad_json_option_is_reported(capsys, model: Path) -> None:
    code, err = run(capsys, "build-summary", str(model), "--data-sheet", "Model", "--group-by", "A",
                    "--value", "B", "--kpis", "[oops")
    assert code == 1 and "JSON" in err["error"]
