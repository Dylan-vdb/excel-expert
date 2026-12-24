import csv
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook

XL = Path(__file__).resolve().parents[1] / "xl.py"


def make_xlsx(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["name", "qty"])
    ws.append(["bolt", 5])
    extra = wb.create_sheet("Extra")
    extra.append(["bolt", 2])
    path = tmp_path / "t.xlsx"
    wb.save(path)
    return path


def run_cli(*argv):
    result = subprocess.run(
        [sys.executable, str(XL), *argv],
        capture_output=True, text=True, cwd=str(XL.parent),
    )
    assert result.returncode == 0, result.stderr
    return result.stdout


def test_info_lists_sheets_with_dims(tmp_path):
    out = run_cli("info", str(make_xlsx(tmp_path)))
    lines = out.strip().splitlines()
    assert lines[0].startswith("Data\t")
    assert any(line.startswith("Extra\t") for line in lines)


def test_head_first_rows(tmp_path):
    out = run_cli("head", str(make_xlsx(tmp_path)), "--sheet", "Data", "-n", "1")
    assert out.splitlines() == ["name\tqty"]


def test_to_csv_roundtrip(tmp_path):
    path = make_xlsx(tmp_path)
    out = tmp_path / "out.csv"
    run_cli("to-csv", str(path), "--sheet", "Data", "--out", str(out))
    with out.open(encoding="utf-8", newline="") as handle:
        rows = list(csv.reader(handle))
    assert rows == [["name", "qty"], ["bolt", "5"]]
