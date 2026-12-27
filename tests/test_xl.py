import csv
import subprocess
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference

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


def test_find_literal_two_sheets(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["name", "qty"])
    ws.append(["bolt", 5])
    extra = wb.create_sheet("Extra")
    extra.append(["bolt", 2])
    extra.sheet_state = "hidden"
    path = tmp_path / "t.xlsx"
    wb.save(path)

    out = run_cli("find", str(path), "bolt")
    assert out.splitlines() == ["Data!A2\tbolt", "Extra!A1\tbolt"]
    out = run_cli("find", str(path), "BOLT")
    assert out.splitlines() == ["Data!A2\tbolt", "Extra!A1\tbolt"]
    out = run_cli("find", str(path), "5")
    assert out.splitlines() == ["Data!B2\t5"]


def test_find_sheet_limit(tmp_path):
    path = make_xlsx(tmp_path)
    out = run_cli("find", str(path), "bolt", "--sheet", "Data")
    assert out.splitlines() == ["Data!A2\tbolt"]
    out = run_cli("find", str(path), "bolt", "--sheet", "Extra")
    assert out.splitlines() == ["Extra!A1\tbolt"]


def test_find_regex(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["bolt"])
    path = tmp_path / "t.xlsx"
    wb.save(path)

    out = run_cli("find", str(path), "ol", "--regex")
    assert out.splitlines() == ["Data!A1\tbolt"]
    out = run_cli("find", str(path), "B.LT", "--regex")
    assert out.splitlines() == ["Data!A1\tbolt"]
    out = run_cli("find", str(path), "zz", "--regex")
    assert out == ""


def test_find_no_match(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["nothing", "here"])
    wb.create_sheet("Empty")
    path = tmp_path / "t.xlsx"
    wb.save(path)

    out = run_cli("find", str(path), "bolt")
    assert out == ""


def test_find_literal_contains_a1_stringform(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["AB2"] = "bolt"
    ws["C1"] = 2.5
    extra = wb.create_sheet("Extra")
    extra["A1"] = "BoLt"
    path = tmp_path / "t.xlsx"
    wb.save(path)

    out = run_cli("find", str(path), "ol")
    assert out.splitlines() == ["Data!AB2\tbolt", "Extra!A1\tBoLt"]
    out = run_cli("find", str(path), "OL")
    assert out.splitlines() == ["Data!AB2\tbolt", "Extra!A1\tBoLt"]
    out = run_cli("find", str(path), "2.5")
    assert out.splitlines() == ["Data!C1\t2.5"]


def test_find_skips_chartsheet(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "bolt"
    cs = wb.create_chartsheet("Chart1")
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=1))
    cs.add_chart(ch)
    path = tmp_path / "t.xlsx"
    wb.save(path)

    out = run_cli("find", str(path), "bolt")
    assert out.splitlines() == ["Data!A1\tbolt"]
