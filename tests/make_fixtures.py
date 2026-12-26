#!/usr/bin/env python3
"""make_fixtures — generate the synthetic ZZ-Test fixture set into state/fixtures/.

Inventory (S9 "Fixtures" section; every file under state/fixtures/ starts
ZZ-Test per the POPIA AC3 sweep — client-identifiable content never enters
this repo; all names are synthetic):

- ZZ-Test-mgmt_accounts.xlsx — 3 sheets: "Income Statement" (SUM formulas +
  an embedded Total row), "TB" (SUMIFS extract, DD/MM text dates plus one
  ambiguous 01/02/2026), "Mapping" (account mapping tab). ZA-formatted
  numbers (NBSP thousands, R prefix, comma decimals) beside true numerics;
  real statement dates; a broken external-link stub; a workbook-level
  defined name.
- ZZ-Test-mgmt_accounts_1904.xlsx — same shape with the date1904 epoch set;
  extraction must normalize to the same ISO dates.
- ZZ-Test-price_list.xlsm — macro-bearing: empty xl/vbaProject.bin in the
  zip. Inventoried metadata-only, never extracted.
- ZZ-Test-csv_export.csv + ZZ-Test-csv_export_baseline.json — platform-export
  header drift for diff_headers_schema. The baseline holds the prior export's
  headers; the live csv drifted (renamed / shifted / removed / added).
- .xlsb is NOT faked here: openpyxl cannot write it and the format belongs to
  the extension/zip-magic classifier unit tests only.

Run: python tests/make_fixtures.py [--dest state/fixtures]
"""
import argparse
import csv
import datetime as dt
import json
import shutil
import zipfile
from pathlib import Path

import xlsxwriter

ROOT = Path(__file__).resolve().parents[1]

NBSP = "\u00a0"


def za(value):
    """ZA text number: NBSP thousands separator, comma decimals."""
    return value.replace(" ", NBSP)


INCOME_ACCOUNTS = [
    ("Sales Domestic", 12500.5, 13200.75, 14100.25),
    ("Sales Export", 9800, za("10 100,50"), 10250),
    ("Sales Restated", za("R4 250,75"), 4300, za("4 400,00")),
    ("Cost of Sales", -6200.25, -6350, -6100.5),
    ("Operating Expense", -2100, za("-2 150,25"), -2200),
    ("Interest Paid", -150, -150, -150),
]
INCOME_DATES = [dt.date(2026, 3, 15 + i) for i in range(len(INCOME_ACCOUNTS))]

TB_ROWS = [
    ("ZZ-1001", "15/03/2026", 12500.5, None),
    ("ZZ-1002", "31/12/2025", za("9 800,00"), None),
    ("ZZ-1003", "14/01/2026", None, za("R4 250,75")),
    ("ZZ-1004", "01/02/2026", None, 4300),
    ("ZZ-1005", "20/03/2026", za("6 200,25"), None),
    ("ZZ-1006", "25/03/2026", None, za("150,00")),
]
MAPPING = [
    ("ZZ-1001", "Sales Domestic"),
    ("ZZ-1002", "Sales Export"),
    ("ZZ-1003", "Sales Restated"),
    ("ZZ-1004", "Cost of Sales"),
    ("ZZ-1005", "Operating Expense"),
    ("ZZ-1006", "Interest Paid"),
]

def write_income_statement(ws, bold, date_fmt):
    headers = ["Account", "Jan", "Feb", "Mar", "Total", "Statement Date"]
    for col, text in enumerate(headers):
        ws.write(0, col, text, bold)
    for r, (account, jan, feb, mar) in enumerate(INCOME_ACCOUNTS, start=1):
        ws.write(r, 0, account)
        ws.write(r, 1, jan)
        ws.write(r, 2, feb)
        ws.write(r, 3, mar)
        ws.write_formula(r, 4, "=SUM(B%d:D%d)" % (r + 1, r + 1))
        ws.write(r, 5, INCOME_DATES[r - 1], date_fmt)
    first, last = 1, len(INCOME_ACCOUNTS)
    total_row = last + 1
    ws.write(total_row, 0, "Total")
    for col in range(1, 4):
        letter = chr(ord("B") + col - 1)
        ws.write_formula(total_row, col, "=SUM(%s%d:%s%d)" % (letter, first + 1, letter, last + 1))
    ws.write_formula(total_row, 4, "=SUM(E%d:E%d)" % (first + 1, last + 1))
    ws.write(total_row, 5, INCOME_DATES[-1], date_fmt)
    # rows after the embedded Total row: the Total stays mid-table
    ws.write(total_row + 2, 0, "Other Income")
    ws.write(total_row + 2, 1, za("1 200,00"))
    ws.write(total_row + 3, 0, "Total Operating")
    ws.write_formula(total_row + 3, 4, "=SUM(E2:E%d)" % (total_row + 3))


def write_tb(ws, bold):
    headers = ["Account", "Date", "Debit", "Credit"]
    for col, text in enumerate(headers):
        ws.write(0, col, text, bold)
    for r, (code, date_text, debit, credit) in enumerate(TB_ROWS, start=1):
        ws.write(r, 0, code)
        ws.write(r, 1, date_text)
        if debit is not None:
            ws.write(r, 2, debit)
        if credit is not None:
            ws.write(r, 3, credit)
    ws.write(len(TB_ROWS) + 1, 0, "Sales Total")
    ws.write_formula(len(TB_ROWS) + 1, 2, '=SUMIFS(C2:C7,A2:A7,"ZZ-100*")')
    ws.write_formula(len(TB_ROWS) + 2, 2, "=SUMIFS(C2:C7,A2:A7,Mapping!A2)")


def write_mapping(ws, bold):
    headers = ["Code", "Name"]
    for col, text in enumerate(headers):
        ws.write(0, col, text, bold)
    for r, (code, name) in enumerate(MAPPING, start=1):
        ws.write(r, 0, code)
        ws.write(r, 1, name)
    ws.write(0, 4, "ExtBudgetStub")
    ws.write_formula(0, 5, "='[ZZ-Test-missing-budget.xlsx]Sheet1'!A1")


def build_mgmt_accounts(path, date_1904):
    wb = xlsxwriter.Workbook(str(path), {"date_1904": date_1904})
    bold = wb.add_format({"bold": True})
    ws = wb.add_worksheet("Income Statement")
    date_fmt = wb.add_format({"num_format": "yyyy-mm-dd"})
    write_income_statement(ws, bold, date_fmt)
    ws = wb.add_worksheet("TB")
    write_tb(ws, bold)
    ws = wb.add_worksheet("Mapping")
    write_mapping(ws, bold)
    wb.define_name("ZZTest_Accounts", "=Income Statement!$A$1:$E$11")
    wb.close()
    inject_external_link_stub(path)


def inject_external_link_stub(path):
    """Wire a broken external link (missing external workbook) into the zip."""
    with zipfile.ZipFile(str(path)) as zin:
        items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    ext = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        b' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        b'<externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames></externalBook></externalLink>'
    )
    items["xl/externalLinks/externalLink1.xml"] = ext
    items["xl/externalLinks/_rels/externalLink1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/workbook" Target="../../ZZ-Test-missing-budget.xlsx"/></Relationships>'
    )
    rels = items["xl/_rels/workbook.xml.rels"].decode("utf-8")
    if 'Target="externalLinks/externalLink1.xml"' not in rels:
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="rIdExt1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>')
        items["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    wbxml = items["xl/workbook.xml"].decode("utf-8")
    if "<externalReferences>" not in wbxml:
        wbxml = wbxml.replace(
            "</sheets>",
            '</sheets><externalReferences><externalReference xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdExt1"/></externalReferences>')
        items["xl/workbook.xml"] = wbxml.encode("utf-8")
    ct = items["[Content_Types].xml"].decode("utf-8")
    if 'PartName="/xl/externalLinks/externalLink1.xml"' not in ct:
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>')
        items["[Content_Types].xml"] = ct.encode("utf-8")
    tmp = path.with_suffix(".fixtures-tmp.zip")
    with zipfile.ZipFile(str(tmp), "w") as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    shutil.move(str(tmp), str(path))


def build_price_list(path):
    wb = xlsxwriter.Workbook(str(path))
    bold = wb.add_format({"bold": True})
    ws = wb.add_worksheet("PriceList")
    ws.write(0, 0, "Item", bold)
    ws.write(0, 1, "Price", bold)
    for r, (item, price) in enumerate(
        [("ZZ-Test Widget", 12.5), ("ZZ-Test Bolt", 0.8), ("ZZ-Test Panel", 99.95)], start=1):
        ws.write(r, 0, item)
        ws.write(r, 1, price)
    wb.close()
    inject_vba_project(path)


def inject_vba_project(path):
    """Add the empty xl/vbaProject.bin so the workbook is macro-bearing (.xlsm)."""
    with zipfile.ZipFile(str(path)) as zin:
        items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
    items.setdefault("xl/vbaProject.bin", b"")
    ct = items["[Content_Types].xml"].decode("utf-8")
    if 'PartName="/xl/vbaProject.bin"' not in ct:
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
        items["[Content_Types].xml"] = ct.encode("utf-8")
    tmp = path.with_suffix(".fixtures-tmp.zip")
    with zipfile.ZipFile(str(tmp), "w") as zout:
        for name, data in items.items():
            zout.writestr(name, data)
    shutil.move(str(tmp), str(path))


CSV_HEADERS = ["product", "id", "quantity", "unit_price", "total"]
BASELINE_HEADERS = ["id", "product", "qty", "price", "region"]
CSV_ROWS = [
    ["ZZ-Test Widget", "W-1", 4, 12.5, 50.0],
    ["ZZ-Test Bolt", "B-1", 100, 0.8, 80.0],
    ["ZZ-Test Panel", "P-1", 2, 99.95, 199.9],
]

def write_csv_export(dest):
    path = dest / "ZZ-Test-csv_export.csv"
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(CSV_HEADERS)
        writer.writerows(CSV_ROWS)
    baseline = {
        "version": 1,
        "source": "prior platform export baseline for diff_headers_schema",
        "sheet": "csv_export",
        "headers": BASELINE_HEADERS,
    }
    (dest / "ZZ-Test-csv_export_baseline.json").write_text(
        json.dumps(baseline, indent=2) + "\n", encoding="utf-8")




# --------------------------------------------------------------------------
# xl-008 S1: BROKING-pattern hostile book + paired register (ZZ-Test only)
# --------------------------------------------------------------------------

HOSTILE_TABS = [
    ("FEB", [
        (1, "ZZ-Test Broker A", "(R 1\u00a0234,56)", "05.02.2026", "05.02", "ZZ-Test broker a"),
        (2, "ZZ-Test Broker B", 12500.5, "12.02.2026", "12.02", "Broker B (Pty) Ltd"),
        (3, "ZZ-Test Broker C", "(1 100 000,00)", "28.02.2026", "28.02", "ZZ-TEST BROKER C"),
        (4, "ZZ-Test Broker D", "#REF!", "03.02.2026", "03.02", "zz-test broker d"),
    ]),
    ("MARCH2026", [
        (1, "ZZ-Test Broker E", "R4 250,75", "15.03.2026", "15.03", "ZZ-Test broker e"),
        (2, "ZZ-Test Broker F", "#VALUE!", "20.03.2026", "20.03", "Broker F (Pty) Ltd"),
        (3, "ZZ-Test Broker G", "-2 150,25", "31.03.2026", "31.03", "ZZ-TEST BROKER G"),
        (4, "ZZ-Test Broker H", "(R 9 800,00)", "05.03.2026", "05.03", "zz-test broker h"),
    ]),
    ("NOV26", [
        (1, "ZZ-Test Broker I", "6 200,25", "10.11.2026", "10.11", "ZZ-Test broker i"),
        (2, "ZZ-Test Broker J", "#DIV/0!", "25.11.2026", "25.11", "Broker J (Pty) Ltd"),
        (3, "ZZ-Test Broker K", "(1 234,56)", "30.11.2026", "30.11", "ZZ-TEST BROKER K"),
        (4, "ZZ-Test Broker L", "150,00", "18.11.2026", "18.11", "zz-test broker l"),
    ]),
]
HOSTILE_FIELDS = ["Ref", "Entity", "Amount", "DotDate", "YearlessDate", "Alias"]


def write_hostile_tab(ws, bold, rows):
    ws.merge_range(0, 0, 0, len(HOSTILE_FIELDS) - 1, "Broking Register", bold)
    for col, text in enumerate(HOSTILE_FIELDS):
        ws.write(1, col, text, bold)
    for r, (ref, entity, amount, dot, yearless, alias) in enumerate(rows, start=2):
        ws.write(r, 0, ref)
        ws.write(r, 1, entity)
        ws.write(r, 2, amount)
        ws.write(r, 3, dot)
        ws.write(r, 4, yearless)
        ws.write(r, 5, alias)
    ws.write(len(rows) + 2, 0, "Total")
    ws.write_formula(len(rows) + 2, 2, "=SUM(C3:C%d)" % (len(rows) + 2))


def build_hostile_book(path):
    wb = xlsxwriter.Workbook(str(path))
    bold = wb.add_format({"bold": True})
    for tab, rows in HOSTILE_TABS:
        ws = wb.add_worksheet(tab)
        write_hostile_tab(ws, bold, rows)
    for name in ("Sheet1", "Sheet2", "Sheet3"):
        wb.add_worksheet(name)  # empty default-named WIP tabs, out of scope
    hidden = wb.add_worksheet("LedgerH")
    hidden.hide()
    hidden.write(0, 0, "ZZ-Test Ledger H", bold)
    hidden.write(1, 0, "R 1 000,00")
    pivot = wb.add_worksheet("PivotSummary")
    pivot.write(0, 0, "PivotSummary cache", bold)
    pivot.write(1, 0, "source: FEB")
    wb.close()


REGISTER_FIELDS = ["Ref", "Name", "Amount", "Status", "Region"]
REGISTER_A = [
    ("K-01", "ZZ-Test Alpha", 1000.0, "open", "North"),
    ("K-02", "ZZ-Test Bravo", 2500.5, "closed", "South"),
    ("K-03", "ZZ-Test Charlie", 4300.0, "open", "East"),
    ("K-04", "ZZ-Test Delta", 12500.0, "open", "West"),
    ("K-05", "ZZ-Test Echo", 800.25, "closed", "North"),
]
REGISTER_B = [
    ("K-02", "ZZ-Test Bravo", 2500.5, "closed", "South"),
    ("K-03", "ZZ-Test Charlie", 4300.0, "open", "East"),
    ("K-04", "ZZ-Test Delta", 12600.0, "open", "West"),       # CHANGED amount
    ("K-05", "ZZ-Test Echo", 800.25, "flagged", "North"),     # flag flip
    ("K-06", "ZZ-Test Foxtrot", 900.0, "open", "South"),      # NEW row
    ("K-07", "ZZ-Test Foxtrot", 900.0, "open", "South"),     # re-capture pair: same substantive fields, different key
]


def write_register(path, rows):
    wb = xlsxwriter.Workbook(str(path))
    bold = wb.add_format({"bold": True})
    ws = wb.add_worksheet("Register")
    for col, text in enumerate(REGISTER_FIELDS):
        ws.write(0, col, text, bold)
    for r, row in enumerate(rows, start=1):
        ws.write_row(r, 0, row)
    wb.close()


def generate(dest):
    dest.mkdir(parents=True, exist_ok=True)
    for child in sorted(dest.iterdir()):
        if child.is_dir():
            shutil.rmtree(child)
        else:
            child.unlink()
    build_mgmt_accounts(dest / "ZZ-Test-mgmt_accounts.xlsx", date_1904=False)
    build_mgmt_accounts(dest / "ZZ-Test-mgmt_accounts_1904.xlsx", date_1904=True)
    build_price_list(dest / "ZZ-Test-price_list.xlsm")
    write_csv_export(dest)
    build_hostile_book(dest / "ZZ-Test-broking_hostile.xlsx")
    write_register(dest / "ZZ-Test-register_vA.xlsx", REGISTER_A)
    write_register(dest / "ZZ-Test-register_vB.xlsx", REGISTER_B)
    for child in sorted(dest.iterdir()):
        print("fixture", child.name)


def main(argv=None):
    parser = argparse.ArgumentParser(prog="make_fixtures")
    parser.add_argument("--dest", default=None, help="fixtures directory (default: <repo>/state/fixtures)")
    args = parser.parse_args(argv)
    dest = Path(args.dest).resolve() if args.dest else ROOT / "state" / "fixtures"
    generate(dest)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
