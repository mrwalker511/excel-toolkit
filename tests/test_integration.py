"""End-to-end CLI test: messy 500-row export -> normalize -> build-summary -> audit.

Runs the real ``excel-toolkit`` command line in a subprocess, the way an agent
would, and checks the two publish gates: zero CRITICAL/HIGH audit issues and
every command's stdout JSON strictly under 8,000 characters.
"""

from __future__ import annotations

import hashlib
import json
import os
import random
import shutil
import subprocess
import sys
from datetime import datetime, timedelta
from pathlib import Path

import openpyxl
import pytest

STDOUT_LIMIT = 8000
ROWS = 500
REGIONS = ["North", "South", "East", "West", "Central"]


def build_messy_export(path: Path, rows: int = ROWS, seed: int = 7) -> Path:
    """A typical ERP sales export: banner, merged region cells, mixed dates,
    currency text, parenthesis negatives, padded names, duplicate lines,
    subtotals, a grand total and a footer around ``rows`` real invoices."""
    rnd = random.Random(seed)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales Export"
    ws["A1"] = "ACME Corp - Sales Detail Report"
    ws.merge_cells("A1:F1")
    ws["A2"] = "Period: Jan-Jun 2026"
    ws.append([])
    ws.append(["Region", "  Invoice Date ", "Customer", "Product", "Amount", "Invoice #"])
    customers = ["Alpha Ltd", "Beta Inc", "Gamma Co", "Delta LLC", "Epsilon", "Zeta Group", "Eta Partners"]
    products = ["Widget", "Gadget", "Service Plan", "Install"]
    date_formats = [None, "%m/%d/%Y", "%Y-%m-%d", "%b %d, %Y"]
    invoice = 1
    for region in REGIONS:
        first = ws.max_row + 1
        subtotal = 0.0
        for i in range(rows // len(REGIONS)):
            day = datetime(2026, 1, 1) + timedelta(days=rnd.randrange(0, 181))
            fmt = date_formats[i % 4]
            amount = round(rnd.uniform(-300, 5000), 2)
            subtotal += amount
            if amount < 0:
                shown: object = f"({abs(amount):,.2f})"
            else:
                shown = [f"${amount:,.2f}", amount, f"{amount:.2f}"][i % 3]
            customer = rnd.choice(customers)
            if i % 7 == 0:
                customer = f"  {customer}  "
            ws.append([region if i == 0 else None, day if fmt is None else day.strftime(fmt),
                       customer, rnd.choice(products), shown, f"INV-{invoice:05d}"])
            invoice += 1
        ws.merge_cells(start_row=first, start_column=1, end_row=ws.max_row, end_column=1)
        last = [c.value for c in ws[ws.max_row]]
        ws.append([region, *last[1:]])  # exact duplicate line
        ws.append([f"Subtotal {region}", None, None, None, f"${subtotal:,.2f}", None])
    ws.append([])
    ws.append(["Grand Total", None, None, None, "$999,999.00", None])
    ws.append(["Report generated 2026-07-01 by ERP"])
    wb.save(path)
    return path


def _command() -> list[str]:
    exe = shutil.which("excel-toolkit")
    if exe is None:
        venv_exe = Path(sys.executable).with_name("excel-toolkit")
        exe = str(venv_exe) if venv_exe.exists() else None
    return [exe] if exe else [sys.executable, "-m", "excel_toolkit"]


def run_cli(*args: str, cwd: Path) -> dict:
    env = dict(os.environ)
    src = str(Path(__file__).resolve().parents[1] / "src")
    env["PYTHONPATH"] = src + os.pathsep + env.get("PYTHONPATH", "")
    proc = subprocess.run([*_command(), *args], cwd=cwd, env=env, capture_output=True, text=True, timeout=300)
    assert proc.returncode == 0, f"{args[0]} failed: {proc.stdout}\n{proc.stderr}"
    out = proc.stdout.strip()
    assert len(out) < STDOUT_LIMIT, f"{args[0]} printed {len(out)} characters"
    assert "\n" not in out, "each command prints exactly one JSON line"
    return json.loads(out)


def sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


@pytest.fixture(scope="module")
def pipeline(tmp_path_factory) -> dict:
    work = tmp_path_factory.mktemp("e2e")
    source = build_messy_export(work / "sales_export.xlsx")
    before = sha(source)
    norm = run_cli("normalize", source.name, cwd=work)
    summary = run_cli(
        "build-summary", norm["output_path"], "--data-sheet", norm["sheet"],
        "--group-by", "Region", "--value", "Amount", "--date", "Invoice Date",
        "--bullet", "Reviewed by finance before the board pack", cwd=work,
    )
    audit = run_cli("audit", summary["output_path"], cwd=work)
    return {"work": work, "source": source, "before": before, "normalize": norm,
            "summary": summary, "audit": audit}


def test_normalize_recovers_all_500_rows(pipeline) -> None:
    norm = pipeline["normalize"]
    assert norm["rows_out"] == ROWS
    assert norm["removed_subtotals"] == len(REGIONS) + 1  # region subtotals + grand total
    assert norm["removed_duplicates"] == len(REGIONS)
    assert norm["removed_footers"] == 1
    assert norm["unparsed_values"] == 0
    assert norm["columns"]["Amount"] == "currency"
    assert norm["columns"]["Invoice Date"] == "date"
    assert Path(norm["power_query_path"]).exists()


def test_source_export_is_never_modified(pipeline) -> None:
    assert sha(pipeline["source"]) == pipeline["before"]


def test_summary_is_live_formulas(pipeline) -> None:
    summary = pipeline["summary"]
    assert summary["passed"] is True
    assert summary["hardcoded_number_cells"] == 0
    assert summary["groups_total"] == len(REGIONS)
    wb = openpyxl.load_workbook(summary["output_path"], data_only=False)
    ws = wb["Executive_Summary"]
    assert wb.sheetnames[0] == "Executive_Summary"
    for kpi in summary["kpis"]:
        coord = kpi["cell"].split("!")[1]
        assert str(ws[coord].value).startswith("=")
    numbers = [c.coordinate for row in ws.iter_rows() for c in row
               if isinstance(c.value, (int, float)) and not isinstance(c.value, bool)]
    assert numbers == []


def test_audit_has_no_critical_or_high(pipeline) -> None:
    counts = pipeline["audit"]["counts_by_severity"]
    assert counts.get("CRITICAL", 0) == 0
    assert counts.get("HIGH", 0) == 0
    assert all(i["severity"] not in ("CRITICAL", "HIGH") for i in pipeline["audit"]["issues"])


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_summary_totals_match_clean_data_after_recalc(pipeline) -> None:
    from excel_toolkit.verifier import recalculate

    summary = pipeline["summary"]
    recalced = recalculate(summary["output_path"], pipeline["work"] / "recalc")
    wb = openpyxl.load_workbook(recalced, data_only=True)
    data = wb[pipeline["normalize"]["sheet"]]
    header = [c.value for c in data[1]]
    col = header.index("Amount")
    expected = sum(r[col] for r in data.iter_rows(min_row=2, values_only=True) if r[col] is not None)
    total_cell = summary["kpis"][0]["cell"].split("!")[1]
    assert wb["Executive_Summary"][total_cell].value == pytest.approx(expected, abs=0.01)


def test_cli_errors_are_json(tmp_path: Path) -> None:
    env = dict(os.environ)
    env["PYTHONPATH"] = str(Path(__file__).resolve().parents[1] / "src") + os.pathsep + env.get("PYTHONPATH", "")
    proc = subprocess.run([*_command(), "audit", str(tmp_path / "missing.xlsx")], env=env,
                          capture_output=True, text=True, timeout=120)
    assert proc.returncode == 1
    err = json.loads(proc.stdout)
    assert set(err) == {"error", "type"}
    assert len(proc.stdout) < STDOUT_LIMIT
