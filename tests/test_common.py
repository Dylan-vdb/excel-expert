#!/usr/bin/env python3
"""Unit tests for smart-functions/common.py (module + closed inventory).

Same-slice rule: these units cover the common module only. Cross-script edges
(salt-unset refusal, snapshot refuse-overwrite, --strict exit 2) belong to
the lanes' own check files.
"""
import json
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
SF = ROOT / "smart-functions"
sys.path.insert(0, str(SF))

import common  # noqa: E402

PK = b"PK\x03\x04"


def make_sheet(sheet_id="s1", **over):
    sheet = {
        "id": sheet_id,
        "path": "/tmp/s1.xlsx",
        "role": "the cash sheet",
        "feeds": [],
        "fed_by": [],
        "owner": "owner",
        "touch_cadence": "monthly, first week",
        "format": "xlsx",
        "macros": False,
        "client_data": False,
        "sha256": "a" * 64,
        "last_seen": "2026-01-02",
        "location_class": "local",
        "lock_state": "clean",
        "formula_density": 0.0,
        "staleness_status": "fresh",
        "signoff_state": "draft",
        "engagement_ref": None,
        "seasonality_tag": None,
        "pii_classification": "none",
        "last_verified_at": None,
    }
    sheet.update(over)
    return sheet


# --------------------------------------------------------------------------
# ZA parse table
# --------------------------------------------------------------------------

@pytest.mark.parametrize("raw,expected", [
    ("12\u00a0500,00", 12500.0),
    ("10 100,50", 10100.5),
    ("R4 250,75", 4250.75),
    ("R 1 200,50", 1200.5),
    ("150,00", 150.0),
    ("-2 150,25", -2150.25),
    ("12500.5", None),  # dot decimal is not explicit en_ZA -> quarantine
    (12500, 12500.0),
    (None, None),
    ("", None),
    ("12,500.00", None),  # thousands-comma then dot: not en_ZA, quarantine
    ("abc", None),
    # S1 accounting negatives: outer parens -> negative, R inside parens too
    ("(R 1\u00a0234,56)", -1234.56),
    ("(1 100 000,00)", -1100000.0),
    ("(R 9 800,00)", -9800.0),
    ("(12 500,00)", -12500.0),
    ("(R4 250,75)", -4250.75),
    ("(R 1 234,56)", -1234.56),
    # malformed parens text never parses -> caller quarantines, never guessed
    ("(R 1 234,56", None),
    ("(abc)", None),
    ("(see 5)", None),
    ("()", None),
    ("(R)", None),
    # dot-decimal stays rejected inside parens too
    ("(12.5)", None),
    ("(R 12.5)", None),
])
def test_za_number_table(raw, expected):
    assert common.za_number(raw) == expected


@pytest.mark.parametrize("raw,iso,ambiguous", [
    ("15/03/2026", "2026-03-15", False),
    ("25/12/2026", "2026-12-25", False),
    ("01/02/2026", None, True),      # DD/MM vs MM/DD both valid -> quarantine
    ("05/05/2026", None, True),
    ("31/02/2026", None, False),    # invalid day -> unparseable, quarantine raw
    ("not-a-date", None, False),
    (date(2026, 3, 15), "2026-03-15", False),
    (datetime(2026, 3, 15, 10, 0), "2026-03-15", False),
    (None, None, False),
    # S1 ISO year-first: 4-digit lead dash-only, unambiguous, lead width decides
    ("2026-10-31", "2026-10-31", False),
    ("2026-1-5", "2026-01-05", False),
    ("2026-02-30", None, False),   # invalid calendar -> unparseable, never guess
    ("2026-13-01", None, False),
    ("2026-99-99", None, False),
    # slash year-first stays unparseable (excluded, limit documented)
    ("2026/10/31", None, False),
    # dash DD/MM day-first regression row (parses today, preserved)
    ("15-03-2026", "2026-03-15", False),
    # dot-dates day-first by locale, never MM.DD guessing
    ("05.02.2026", "2026-02-05", False),
    ("31.10.2026", "2026-10-31", False),
    ("25.12.2026", "2026-12-25", False),
    ("10.11.2026", "2026-11-10", False),
    ("29.02.2028", "2028-02-29", False),
    ("29.02.2026", None, False),   # invalid calendar -> unparseable
    ("32.01.2026", None, False),
    ("13.13.2026", None, False),
])
def test_za_date_table(raw, iso, ambiguous):
    got_iso, got_amb = common.za_date(raw)
    assert got_iso == iso
    assert got_amb is ambiguous


def test_za_date_yearless_run_clock(monkeypatch):
    monkeypatch.setenv("EXCEL_SMART_RUN_DATE", "2026-10-31")
    # non-adjacent month takes the run-clock year, unambiguous
    assert common.za_date("05.02") == ("2026-02-05", False)
    assert common.za_date("15.07") == ("2026-07-15", False)
    assert common.za_date("31.03") == ("2026-03-31", False)
    # current-or-adjacent month -> quarantine never guess (None, True)
    assert common.za_date("05.10") == (None, True)   # run month Oct
    assert common.za_date("15.09") == (None, True)   # month-1 Sep
    assert common.za_date("18.11") == (None, True)   # month+1 Nov
    assert common.za_date("31.10") == (None, True)
    # year-less invalid calendar -> unparseable, never guess
    assert common.za_date("31.02") == (None, False)
    assert common.za_date("00.13") == (None, False)
    # year boundary: Dec run clock adjacent wraps to Jan
    monkeypatch.setenv("EXCEL_SMART_RUN_DATE", "2026-12-15")
    assert common.za_date("05.01") == (None, True)   # Dec+1 wraps Jan
    assert common.za_date("18.11") == (None, True)   # Dec-1 Nov
    assert common.za_date("05.07") == ("2026-07-05", False)
    # unset clock falls back to today, never crashes
    monkeypatch.delenv("EXCEL_SMART_RUN_DATE", raising=False)
    iso, amb = common.za_date("05.07")
    assert amb is False


@pytest.mark.parametrize("raw", [
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
])
def test_error_literal_closed_seven(raw):
    assert common.error_literal(raw) is True
    assert common.error_literal("  " + raw + " ") is True  # strip, then exact


@pytest.mark.parametrize("raw", [
    "#ref!", "#Ref!", "#REF", "REF!", "#FOO!", " #N/Ax", "N/A",
    "not-a-literal", "", "#div/0!", None, 5,
])
def test_error_literal_negative_rows(raw):
    # closed gate, no over-match: near-misses stay strings for their callers
    assert common.error_literal(raw) is False


@pytest.mark.parametrize("value,expected", [
    ("A\u00a0 B\tc ", "a b c"),
    ("  X  ", "x"),
    ("ZZ-Test\u00a0Broker\u00a0A", "zz-test broker a"),
    (None, ""),
    (5, "5"),
    ("", ""),
])
def test_norm_text_table(value, expected):
    assert common.norm_text(value) == expected


# --------------------------------------------------------------------------
# zip-magic format classifier (incl .xlsb extension+magic; never fake .xlsb)
# --------------------------------------------------------------------------

@pytest.mark.parametrize("ext,magic,token", [
    (".xlsx", PK, "xlsx"),
    (".xlsx", PK, "xlsx"),
    (".xlsm", PK, "xlsm"),
    (".xlsb", PK, "xlsb"),          # extension + magic only: no file faked
    (".csv", None, "csv"),
    (".csv", b"hello", "csv"),
    (".txt", PK, None),
    (".xlsx", b"notzip", None),      # extension lies about the container magic
    (".xlsb", b"notzip", None),
    ("", PK, None),
])
def test_classify_format_parts(ext, magic, token):
    assert common.classify_format_parts(ext, magic) == token


def test_classify_format_real_files(tmp_path):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    xlsx = tmp_path / "t.xlsx"
    wb.save(xlsx)
    assert common.classify_format(xlsx) == "xlsx"
    csv = tmp_path / "t.csv"
    csv.write_text("a,b\n1,2\n", encoding="utf-8")
    assert common.classify_format(csv) == "csv"
    junk = tmp_path / "t.xyz"
    junk.write_bytes(PK + b"rest")
    with pytest.raises(common.SafetyRefusal):
        common.classify_format(junk)


def test_vba_project_present_metadata_only(tmp_path):
    plain = tmp_path / "plain.xlsx"
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active["A1"] = 1
    wb.save(plain)
    assert common.vba_project_present(plain) is False
    macro = tmp_path / "macro.xlsm"
    with zipfile.ZipFile(macro, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("xl/vbaProject.bin", b"")
    assert common.vba_project_present(macro) is True
    assert common.zip_namelist(macro) == ["[Content_Types].xml", "xl/vbaProject.bin"]


def test_open_readonly_refuses_csv(tmp_path):
    csv = tmp_path / "t.csv"
    csv.write_text("a\n", encoding="utf-8")
    with pytest.raises(common.SafetyRefusal):
        common.open_readonly(csv)


# --------------------------------------------------------------------------
# originals-sacred write guard confinement
# --------------------------------------------------------------------------

def test_write_guard_confined_ok(tmp_path):
    src = tmp_path / "src.xlsx"
    src.write_text("x", encoding="utf-8")
    out = tmp_path / "out.xlsx"
    common.assert_writes_confined([out, tmp_path / "sub" / "view.xlsx"], [src])
    common.assert_writes_confined([], [src])


def test_write_guard_refuses_original(tmp_path):
    src = tmp_path / "src.xlsx"
    src.write_text("x", encoding="utf-8")
    with pytest.raises(common.SafetyRefusal):
        common.assert_writes_confined([src], [src])
    with pytest.raises(common.SafetyRefusal):
        common.assert_writes_confined([tmp_path / "other.xlsx", src], [src])


def test_write_guard_refuses_inside_original_directory(tmp_path):
    originals = tmp_path / "sacred"
    originals.mkdir()
    inside = originals / "inner.xlsx"
    inside.write_text("x", encoding="utf-8")
    with pytest.raises(common.SafetyRefusal):
        common.assert_writes_confined([inside], [originals])


# --------------------------------------------------------------------------
# index: cycle / orphan / schema v1
# --------------------------------------------------------------------------

def index_with(sheets, edges):
    return {"version": 1, "sheets": sheets, "edges": edges}


def test_day_one_honest_empty_parses_schema_v1():
    tracked = ROOT / "absorbed-sheets.json"
    data = common.load_index(tracked)
    assert data["version"] == 1
    assert data["sheets"] == []
    assert data["edges"] == []
    errors, warnings = common.validate_index({"version": 1, "sheets": [], "edges": []})
    assert errors == []
    assert warnings == []


def test_index_cycle_edges_errors(tmp_path):
    a, b = make_sheet("a"), make_sheet("b")
    edge = {"from_id": "a", "to_id": "b", "cadence": "d", "note": "n"}
    back = {"from_id": "b", "to_id": "a", "cadence": "d", "note": "n"}
    errors, _ = common.validate_index(index_with([a, b], [edge, back]))
    assert any("cycle" in e for e in errors)
    path = tmp_path / "idx.json"
    path.write_text(json.dumps(index_with([a, b], [edge, back])), encoding="utf-8")
    with pytest.raises(common.IndexValidationError):
        common.load_index(path)


def test_index_cycle_self_loop_errors():
    sheet = make_sheet("a")
    loop = {"from_id": "a", "to_id": "a", "cadence": "d", "note": "n"}
    errors, _ = common.validate_index(index_with([sheet], [loop]))
    assert any("cycle" in e for e in errors)


def test_index_cycle_via_feeds_errors():
    a, b = make_sheet("a", feeds=["b"]), make_sheet("b", feeds=["a"])
    errors, _ = common.validate_index(index_with([a, b], []))
    assert any("cycle" in e for e in errors)


def test_index_orphan_isolated_warns_not_errors(tmp_path):
    sheet = make_sheet("lonely")
    errors, warnings = common.validate_index(index_with([sheet], []))
    assert errors == []
    assert any("isolated" in w for w in warnings)
    path = tmp_path / "idx.json"
    common.save_index(path, index_with([sheet], []))
    data = common.load_index(path)  # warning, not refusal
    assert data["sheets"][0]["id"] == "lonely"


def test_index_unknown_refs_error():
    sheet = make_sheet("a", feeds=["ghost"])
    errors, _ = common.validate_index(index_with([sheet], []))
    assert any("ghost" in e for e in errors)
    edge = {"from_id": "a", "to_id": "ghost", "cadence": "d", "note": "n"}
    errors2, _ = common.validate_index(index_with([make_sheet("a")], [edge]))
    assert any("ghost" in e for e in errors2)


def test_index_missing_required_field_error():
    sheet = make_sheet("a")
    del sheet["role"]
    errors, _ = common.validate_index(index_with([sheet], []))
    assert any("role" in e for e in errors)


def test_index_duplicate_ids_error():
    errors, _ = common.validate_index(index_with([make_sheet("a"), make_sheet("a")], []))
    assert any("duplicate" in e for e in errors)


def test_index_locked_enums_verbatim():
    sheet = make_sheet("a", format="xlsx")  # locked token keeps documented spelling
    errors, _ = common.validate_index(index_with([sheet], []))
    assert errors == []
    bad = make_sheet("a", format="xslx")  # S9 typo token, not locked: refused
    errors2, _ = common.validate_index(index_with([bad], []))
    assert any("format" in e for e in errors2)
    for field, bad_value in [("location_class", "cloud"), ("lock_state", "Locked"),
                             ("staleness_status", "freshy"), ("signoff_state", "drafts"),
                             ("pii_classification", "restricted")]:
        over = make_sheet("a", **{field: bad_value})
        errs, _ = common.validate_index(index_with([over], []))
        assert any(field in e for e in errs), field


def test_index_edge_required_fields():
    edge = {"from_id": "a", "to_id": "b"}
    errors, _ = common.validate_index(index_with([make_sheet("a"), make_sheet("b")], [edge]))
    assert any("cadence" in e for e in errors)
    assert any("note" in e for e in errors)


def test_index_version_must_be_valid(tmp_path):
    errors, _ = common.validate_index({"version": 99, "sheets": [], "edges": []})
    assert errors
    path = tmp_path / "idx.json"
    path.write_text(json.dumps({"version": 99, "sheets": [], "edges": []}), encoding="utf-8")
    with pytest.raises(common.IndexValidationError):
        common.load_index(path)


def test_save_index_atomic_refusal_keeps_previous(tmp_path):
    path = tmp_path / "idx.json"
    common.save_index(path, {"version": 1, "sheets": [], "edges": []})
    before = path.read_text(encoding="utf-8")
    with pytest.raises(common.IndexValidationError):
        common.save_index(path, {"version": 9, "sheets": [], "edges": []})
    assert path.read_text(encoding="utf-8") == before


# --------------------------------------------------------------------------
# xl-012 S1: evidence objects + locked reason-code taxonomy
# --------------------------------------------------------------------------

def test_reason_code_taxonomy_locked():
    assert common.REASON_CODES == (
        "unparseable_date", "error_literal", "ambiguous_date",
        "numeric_coercion", "unparseable_numeric")
    assert common.EVIDENCE_FIELDS == (
        "source_cell", "check_passed", "parse_ambiguous", "reason_code")


def test_evidence_object_fields_and_validation():
    ev = common.evidence_object("TB!B5", False, True, "ambiguous_date")
    assert set(ev) == set(common.EVIDENCE_FIELDS)
    assert common.is_evidence(ev)
    assert not common.is_evidence(dict(ev, confidence=0.9))
    with pytest.raises(ValueError):
        common.evidence_object("TB!B5", False, False, "unparseable_number")
    with pytest.raises(ValueError):
        common.evidence_object("TB!B5", False, True, "error_literal")
    with pytest.raises(ValueError):
        common.evidence_object("TB!B5", 0.9, False, None)


def test_coerce_evidence_deterministic(monkeypatch):
    monkeypatch.setenv("EXCEL_SMART_RUN_DATE", "2026-10-31")
    cases = [
        ("01/02/2026", None, "ambiguous_date", True),
        ("10.11", None, "ambiguous_date", True),
        ("2026/10/31", None, "unparseable_date", False),
        ("#REF!", None, "error_literal", False),
        (True, None, "numeric_coercion", False),
        ("1\u00a0234.56", None, "unparseable_numeric", False),
        ("12\u00a0500,00", 12500.0, None, False),
    ]
    for raw, want_stored, reason, ambiguous in cases:
        stored, ev = common.coerce_evidence(raw, "Calibration!B2")
        assert stored == want_stored, raw
        assert ev == {
            "source_cell": "Calibration!B2",
            "check_passed": reason is None,
            "parse_ambiguous": ambiguous,
            "reason_code": reason,
        }, raw

