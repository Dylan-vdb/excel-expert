#!/usr/bin/env python3
"""common — shared safety core for the excel smart-functions scripts.

Every smart function imports this module (`from common import ...`) so the
safety gates are inherited by composition and never bypassed (AGENTS.md:
"the safety gates survive every composition because they live in common.py").
Deterministic code owns every write and every gate: nothing here calls a
model; a function either runs deterministically or refuses.

Landmines this core resolves (do not copy xl.py blindly):
- cached-value reads are NEVER the default: formula counting and every open
  path read data_only=False so formulas surface as formulas (xl.py:18
  data_only=True is pilot-only and not inherited).
- .xlsm/.xlsb are inventoried metadata-only via the zip namelist
  (xl/vbaProject.bin presence -> macros bool); load_vba=True is never passed
  and no code path runs user VBA.
"""
from __future__ import annotations

import csv as _csv
import hashlib
import json
import os
import re
import sys
import tempfile
import zipfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

WINDOWS_EPOCH = datetime(1899, 12, 30, 0, 0)  # openpyxl default workbook epoch

# Locked index enums. The format token set was documented as `xslx` in S9 (a
# spec typo the run preserved verbatim and flagged to PM pre-PR); corrected to
# `xlsx` at PM review 2026-12-25 while the index was still honestly empty.
FORMAT_TOKENS = ("xlsx", "xlsm", "xlsb", "csv")
LOCATION_TOKENS = ("local", "onedrive", "network", "dropbox")
LOCK_TOKENS = ("clean", "locked", "cloud_sync")
STALENESS_TOKENS = ("fresh", "stale_upstream", "missing", "drifted")
SIGNOFF_TOKENS = ("draft", "reviewed", "locked_period", "filed")
PII_TOKENS = ("none", "low", "popia_restricted")

INDEX_VERSION = 2

SHEET_FIELDS = (
    "id", "path", "role", "feeds", "fed_by", "owner", "touch_cadence",
    "format", "macros", "client_data", "sha256", "last_seen",
    "location_class", "lock_state", "formula_density", "staleness_status",
    "signoff_state", "engagement_ref", "seasonality_tag",
    "pii_classification", "last_verified_at",
)
EDGE_FIELDS = ("from_id", "to_id", "cadence", "note")

# Tunable later (S9: formula_density > 0 -> read-only as the v1 default gate,
# tunable later): a workbook whose density is strictly above this threshold
# refuses write-mode opens through open_workbook(write=True).
FORMULA_READONLY_THRESHOLD = 0.0

NBSP = "\u00a0"
ZA_SPACE = re.compile(r"[\u00a0 ]")


class SafetyRefusal(SystemExit):
    """Exit-style refusal when a safety gate refuses an operation."""


class IndexValidationError(ValueError):
    """Index data violates the schema; loading refuses."""


# --------------------------------------------------------------------------
# format classifier (extension + zip magic)
# --------------------------------------------------------------------------

def classify_format_parts(extension, magic):
    """Return the locked format token for (extension, magic), else None.

    Extension names the format; the zip magic (PK\\x03\\x04) backs the Office
    Open XML container formats (.xlsx/.xlsm/.xlsb). .csv carries no magic.
    A container extension without container magic classifies as None: never
    fake a format the magic does not support.
    """
    ext = (extension or "").lower()
    if ext == ".csv":
        return "csv"
    if ext == ".xlsx":
        token = "xlsx"
    elif ext == ".xlsm":
        token = "xlsm"
    elif ext == ".xlsb":
        token = "xlsb"
    else:
        return None
    if magic is not None and not magic.startswith(b"PK\x03\x04"):
        return None
    return token


def read_magic(path, size=4):
    path = Path(path)
    if not path.is_file():
        return None
    with path.open("rb") as handle:
        return handle.read(size)


def classify_format(path):
    """Classify a workbook path into its locked format token.

    Extension first, zip magic as the container check; extension and magic
    must agree or the format refuses.
    """
    path = Path(path)
    token = classify_format_parts(path.suffix, read_magic(path))
    if token is None:
        raise SafetyRefusal("unsupported or mismatched format: %s" % path)
    return token


# --------------------------------------------------------------------------
# sha256
# --------------------------------------------------------------------------

def sha256_file(path):
    path = Path(path)
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


# --------------------------------------------------------------------------
# workbook opening: format gates, macros metadata-only, read-only default
# --------------------------------------------------------------------------

def zip_namelist(path):
    path = Path(path)
    with zipfile.ZipFile(path) as zf:
        return zf.namelist()


def vba_project_present(path):
    """Macro presence: xl/vbaProject.bin inside the zip namelist.

    Metadata-only inventory for .xlsm/.xlsb: the presence flag is read from
    the zip; VBA is never loaded and never executed. Plain .xlsx/.csv report
    False.
    """
    path = Path(path)
    token = classify_format(path)
    if token == "csv":
        return False
    try:
        names = zip_namelist(path)
    except zipfile.BadZipFile:
        return False
    return "xl/vbaProject.bin" in names


def workbook_macros(path):
    """macros bool for an inventoried workbook (vbaProject presence)."""
    return vba_project_present(path)


def open_readonly(path, data_only=False):
    """Open a workbook read-only.

    Default data_only=False (landmine: cached-value reads are never the
    default; formulas surface as formulas). keep_vba stays False so VBA is
    never loaded. .xlsb refuses: openpyxl cannot read the binary format and
    .xlsb stays metadata-only zip inventory.
    """
    path = Path(path)
    token = classify_format(path)
    if token == "csv":
        raise SafetyRefusal(
            "csv workbooks open through open_csv, not open_readonly: %s" % path)
    if token == "xlsb":
        raise SafetyRefusal(
            ".xlsb stays metadata-only zip inventory (macros bool via "
            "vba_project_present); openpyxl cannot read it: %s" % path)
    return load_workbook(path, read_only=True, data_only=data_only, keep_vba=False)


def open_cached(path):
    """Explicit opt-in for cached values; callers state intent in code."""
    return open_readonly(path, data_only=True)


def open_csv(path):
    """Open a csv workbook as text rows (format token csv)."""
    path = Path(path)
    token = classify_format(path)
    if token != "csv":
        raise SafetyRefusal("not a csv workbook: %s" % path)
    handle = path.open("r", encoding="utf-8-sig", newline="")
    reader = _csv.reader(handle)
    return handle, reader


def count_formulas(workbook):
    """(formulas, non_empty_cells) over every sheet, read_only-friendly.

    Formulas are cells with data_type 'f' read data_only=False; cached values
    are never counted as formulas.
    """
    formulas = 0
    non_empty = 0
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                non_empty += 1
                if cell.data_type == "f":
                    formulas += 1
    return formulas, non_empty


def formula_density(workbook):
    """formulas / non-empty cells; 0.0 when the workbook has no cells."""
    formulas, non_empty = count_formulas(workbook)
    if not non_empty:
        return 0.0
    return formulas / non_empty


def write_allowed(path):
    """formula_density > 0 gates write-mode off by default (tunable later)."""
    wb = open_readonly(path)
    try:
        density = formula_density(wb)
    finally:
        wb.close()
    return density <= FORMULA_READONLY_THRESHOLD


def open_workbook(path, write=False):
    """Open a workbook through the safety gates.

    write=True refuses when formula_density > 0 (read-only default gate) or
    the format is metadata-only inventory (.xlsm/.xlsb: macros never
    executed). Returns the openpyxl workbook read-only, data_only=False.
    """
    path = Path(path)
    token = classify_format(path)
    if token in ("xlsm", "xlsb"):
        if write:
            raise SafetyRefusal(
                "%s stays read-only inventory (macros never executed)" % path)
        if token == "xlsb":
            raise SafetyRefusal(
                ".xlsb stays metadata-only zip inventory: %s" % path)
        return open_readonly(path)
    if write and not write_allowed(path):
        raise SafetyRefusal(
            "formula_density > 0 gates %s read-only by default" % path)
    return open_readonly(path)


# --------------------------------------------------------------------------
# date1904
# --------------------------------------------------------------------------

def detect_1904(workbook):
    """date1904 detection: Workbook.epoch != default 1899-12-30."""
    return workbook.epoch != WINDOWS_EPOCH


def serial_to_iso(serial, workbook):
    """Excel serial -> ISO date using the workbook's own epoch (1904-safe)."""
    value = from_excel(serial, epoch=workbook.epoch)
    if isinstance(value, datetime):
        return value.date().isoformat()
    return str(value)


def cell_iso(value):
    """datetime/date -> ISO date string; None and non-dates pass through."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value

# --------------------------------------------------------------------------
# ZA locale parsing: NBSP thousands, R prefix, comma decimals (en_ZA explicit)
# --------------------------------------------------------------------------

def za_number(raw):
    """Parse a ZA-formatted number -> float, else None (quarantine).

    Accepts NBSP or plain-space thousands separators, an optional leading
    R (currency) prefix, and the comma decimal separator explicit en_ZA
    ("12 500,00", "R4 250,75", "-2 150,25"). Accounting negatives wrapped in
    outer parentheses ("(R 1 234,56)", "(1 100 000,00)", R inside the parens
    too) parse to their negative value: strip the outer parens -> sign minus,
    then the existing R-prefix/NBSP/comma rules apply unchanged. Dot-decimal
    stays rejected (inside parens too). Malformed parens text returns None.
    Never guesses: anything that does not parse returns None so the caller
    quarantines (sheet, cell, raw).
    """
    if raw is None:
        return None
    if isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    text = str(raw).strip()
    if not text:
        return None
    negative = False
    if text.startswith("R"):
        text = text[1:].strip()
    if text.startswith("(") and text.endswith(")") and len(text) >= 2:
        inner = text[1:-1].strip()
        if not inner:
            return None
        negative = True
        text = inner
        if text.startswith("R"):
            text = text[1:].strip()  # R inside the parens ("(R 1 234,56)")
    if "." in text:
        return None  # dot decimal is not explicit en_ZA -> quarantine, never guess
    cleaned = ZA_SPACE.sub("", text)
    cleaned = cleaned.replace(",", ".")
    try:
        parsed = float(cleaned)
    except ValueError:
        return None
    return -parsed if negative else parsed


def _valid_ymd(year, month, day):
    """Calendar-valid (year, month, day)? Invalid components never guess."""
    if not (1 <= month <= 12):
        return False
    try:
        date(year, month, day)
    except ValueError:
        return False
    return True


def _run_clock_date():
    """Run clock for year-less DD.MM: EXCEL_SMART_RUN_DATE env override.

    Env value is an ISO YYYY-MM-DD date; unset or unparseable falls back to
    date.today() so the parser never crashes on a bad clock value.
    """
    import os
    raw = os.environ.get("EXCEL_SMART_RUN_DATE", "").strip()
    if raw:
        try:
            return date(*[int(part) for part in raw.split("-")[:3]])
        except (ValueError, TypeError):
            pass
    return date.today()


def za_date(raw):
    """Parse a ZA date -> (iso, ambiguous).

    Explicit en_ZA DD/MM/YYYY (slash or dash, 1-2 digit lead, day-first).
    Unambiguous when only one reading is valid (day > 12 forces DD/MM).
    When BOTH readings are valid (day <= 12 and month <= 12) the date is
    ambiguous -> quarantine, never guess: returns (None, True).

    ISO year-first `YYYY-MM-DD` (4-digit lead, dash only) parses unambiguous:
    lead-group width decides -- 4-digit lead = year-first ISO; 1-2 digit lead
    stays day-first DD/MM slash-or-dash unchanged. Slash year-first
    `2026/10/31` stays unparseable (excluded). Invalid calendar components
    (month 13, day 31 in a 30-day month) -> unparseable, never guess.

    Dot-dates parse day-first by locale, never MM.DD guessing:
    `DD.MM.YYYY` unambiguous; year-less `DD.MM` takes the run-clock year
    unless the month is current-or-adjacent (MM in {run_month-1, run_month,
    run_month+1} mod 12) -> quarantine (None, True), never guess. The run
    clock reads EXCEL_SMART_RUN_DATE (ISO) with default date.today().

    Unparseable returns (None, False) meaning "not a date" -> caller
    quarantines as unparseable; (None, True) is ambiguity only.
    """
    if raw is None:
        return None, False
    if isinstance(raw, datetime):
        return raw.date().isoformat(), False
    if isinstance(raw, date):
        return raw.isoformat(), False
    text = str(raw).strip()
    # ISO year-first, dash only, 4-digit lead: unambiguous year-first
    iso_match = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", text)
    if iso_match:
        year, month, day = (int(iso_match.group(i)) for i in (1, 2, 3))
        if not _valid_ymd(year, month, day):
            return None, False  # invalid calendar -> unparseable, never guess
        try:
            return date(year, month, day).isoformat(), False
        except ValueError:
            return None, False
    if re.match(r"^\d{4}/", text):
        return None, False  # slash year-first excluded: unparseable, limit documented
    # dot-dates: day-first by locale, never MM.DD guessing
    dot_match = re.match(r"^(\d{1,2})\.(\d{1,2})\.(\d{4})$", text)
    if dot_match:
        day, month, year = (int(dot_match.group(i)) for i in (1, 2, 3))
        if not _valid_ymd(year, month, day):
            return None, False
        try:
            return date(year, month, day).isoformat(), False
        except ValueError:
            return None, False
    bare_match = re.match(r"^(\d{1,2})\.(\d{1,2})$", text)
    if bare_match:
        day, month = int(bare_match.group(1)), int(bare_match.group(2))
        run = _run_clock_date()
        if not _valid_ymd(run.year, month, day):
            return None, False
        adjacent = {(run.month - 1) % 12 or 12, run.month, run.month % 12 + 1}
        if month in adjacent:
            return None, True  # current-or-adjacent month -> never guess the year
        try:
            return date(run.year, month, day).isoformat(), False
        except ValueError:
            return None, False
    match = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", text)
    if not match:
        return None, False
    first, second, year = int(match.group(1)), int(match.group(2)), int(match.group(3))
    dd_valid = 1 <= first <= 31
    mm_valid = 1 <= second <= 12
    if not (dd_valid and mm_valid):
        return None, False  # not a DD/MM date at all -> quarantine unparseable
    swapped_valid = 1 <= first <= 12 and 1 <= second <= 31
    if swapped_valid:
        return None, True  # ambiguous DD/MM vs MM/DD -> quarantine, never guess
    try:
        return date(year, second, first).isoformat(), False
    except ValueError:
        return None, False

# --------------------------------------------------------------------------
# shared normalization + Excel error literals (S1 parser hardening)
# --------------------------------------------------------------------------

ERROR_LITERALS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")


def error_literal(text):
    """True when text is an Excel error literal, exact match after strip.

    Closed seven (#NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A), exact
    match after strip, case-sensitive: `#ref!` or bare `REF!` are NOT error
    literals (closed gate, no over-match) and stay strings for their callers.
    """
    if text is None:
        return False
    return str(text).strip() in ERROR_LITERALS


# --------------------------------------------------------------------------
# evidence objects + closed reason-code taxonomy (xl-012 S1)
# --------------------------------------------------------------------------
# Confidence is code-derived evidence, never model-reported: every finding /
# answer model carries this four-field object derived from deterministic checks.
REASON_CODES = (
    "unparseable_date",
    "error_literal",
    "ambiguous_date",
    "numeric_coercion",
    "unparseable_numeric",
)
EVIDENCE_FIELDS = ("source_cell", "check_passed", "parse_ambiguous", "reason_code")

_DATE_LIKE = re.compile(r"\d{1,2}[-/]\d{1,2}[-/]\d{2,4}")


def _date_like(text):
    return bool(_DATE_LIKE.search(text))


def _numeric_like(text):
    """Numeric-shaped text (digits with locale markers dot/comma/NBSP/R).

    Extended to parens-wrapped and R-inside-parens accounting shapes so an
    unparseable accounting form quarantines unparseable_numeric (cell+raw+
    reason) instead of sliding into tables as a string. Valid parens
    negatives parse earlier via za_number; this gate catches only the shapes
    za_number refused (malformed parens, dot-decimal inside parens, ...).
    """
    body = text.replace("\u00a0", "").replace(" ", "")
    body = body.replace("(", "").replace(")", "")
    if body.startswith("R"):
        body = body[1:]
    if not re.fullmatch(r"[+-]?[\d.,]+", body):
        return False
    return re.search(r"\d", body) is not None


def coerce_cell(value):
    """Coerce one cell -> (stored, reason_code|None) with locked taxonomy.

    True numerics pass through; dates -> ISO; ZA text numerics parse; text
    dates parse DD/MM with ambiguity quarantined (never guess); formulas
    surface verbatim; anything unparseable quarantines with one of
    REASON_CODES. Deterministic: no model, no float confidence.
    """
    if value is None:
        return None, None
    if isinstance(value, bool):
        return None, "numeric_coercion"
    if isinstance(value, (int, float)):
        return float(value), None
    if isinstance(value, (datetime, date)):
        iso = cell_iso(value)
        if iso is None:
            return None, "unparseable_date"
        return iso, None
    text = str(value)
    if text.startswith("="):
        return text, None  # formulas surface as formulas, never cached values
    if not text.strip():
        return None, None
    number = za_number(text)
    if number is not None:
        return number, None
    iso, ambiguous = za_date(text)
    if ambiguous:
        return None, "ambiguous_date"
    if iso is not None:
        return iso, None
    if _date_like(text):
        return None, "unparseable_date"
    if _numeric_like(text):
        return None, "unparseable_numeric"  # never guess a locale the core refuses
    if error_literal(text):
        return None, "error_literal"  # closed seven, any data cell any column
    return text, None


def evidence_object(source_cell=None, check_passed=False,
                    parse_ambiguous=False, reason_code=None):
    """Build the locked four-field evidence object from deterministic checks.

    `source_cell` is an exact Sheet!A1 (or Sheet!A1:B2) provenance receipt;
    `check_passed` is True when the deterministic check accepted the parse /
    comparison; `parse_ambiguous` is True only when a locale/clock ambiguity
    was detected; `reason_code` is None or one of REASON_CODES.
    """
    if reason_code is not None and reason_code not in REASON_CODES:
        raise ValueError("reason_code %r not in locked taxonomy %s"
                         % (reason_code, "|".join(REASON_CODES)))
    if not isinstance(check_passed, bool) or not isinstance(parse_ambiguous, bool):
        raise ValueError("evidence check_passed/parse_ambiguous must be bool")
    if parse_ambiguous and reason_code != "ambiguous_date":
        raise ValueError("parse_ambiguous requires reason_code ambiguous_date")
    return {
        "source_cell": source_cell,
        "check_passed": check_passed,
        "parse_ambiguous": parse_ambiguous,
        "reason_code": reason_code,
    }


def coerce_evidence(value, source_cell=None):
    """Deterministic (stored, evidence) pair for one cell value."""
    stored, reason = coerce_cell(value)
    return stored, evidence_object(
        source_cell=source_cell,
        check_passed=(reason is None),
        parse_ambiguous=(reason == "ambiguous_date"),
        reason_code=reason,
    )


def evidence_from_reason(source_cell, reason_code):
    """Evidence for a quarantined/failed deterministic check."""
    return evidence_object(
        source_cell=source_cell,
        check_passed=False,
        parse_ambiguous=(reason_code == "ambiguous_date"),
        reason_code=reason_code,
    )


def is_evidence(obj):
    """True when obj is a well-formed locked evidence object."""
    if not isinstance(obj, dict) or set(obj) != set(EVIDENCE_FIELDS):
        return False
    if not isinstance(obj["check_passed"], bool) or not isinstance(obj["parse_ambiguous"], bool):
        return False
    if obj["source_cell"] is not None and not isinstance(obj["source_cell"], str):
        return False
    if obj["reason_code"] is not None and obj["reason_code"] not in REASON_CODES:
        return False
    if obj["parse_ambiguous"] and obj["reason_code"] != "ambiguous_date":
        return False
    return True


def norm_text(value):
    """Single normalization for keys/fields: NBSP->space, whitespace collapse.

    strip, casefold: the same normalization the parser keys compare after
    (NBSP, whitespace collapse, case for text).
    """
    text = "" if value is None else str(value)
    text = text.replace(NBSP, " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip().casefold()


# --------------------------------------------------------------------------
# originals-sacred write guard (inherited by every script via import)
# --------------------------------------------------------------------------

def _resolve(path):
    return Path(path).resolve()


def assert_writes_confined(targets, originals):
    """Refuse writes that would touch an original.

    targets: every path a write would touch. originals: the sacred source
    workbooks (never edited; derived views land in fresh copies). Resolved
    equality refuses; an original directory refuses any target inside it.
    Raises SafetyRefusal listing every violation; returns None when confined.
    """
    originals = [_resolve(p) for p in originals]
    violations = []
    for target in targets:
        resolved = _resolve(target)
        for original in originals:
            if resolved == original:
                violations.append("write target %s is an original" % resolved)
            elif original.is_dir() and original in resolved.parents:
                violations.append(
                    "write target %s is inside original directory %s"
                    % (resolved, original))
    if violations:
        raise SafetyRefusal("; ".join(violations))
    return None


# --------------------------------------------------------------------------
# xl-012 S3: atomic writes + mutation-point guard + source-hash assertion
# --------------------------------------------------------------------------
# XlsxWriter stamps dcterms:created with the wall clock by default; pinning the
# created property gives byte-identical outputs for identical inputs. All
# timestamps belong in metadata (manifest lines, db meta rows), never in output
# bytes that idempotency compares.
DETERMINISTIC_CREATED = datetime(2000, 1, 1)


def mutation_guard(source, target, operation, hash_before=None, log=print):
    """Report the write guard at the mutation point, one concise block.

    Fields: source, target, operation, hash-before. Confines the target away
    from the sacred source via assert_writes_confined before returning the
    guard record; callers invoke this immediately before os.replace.
    """
    source = Path(source)
    target = Path(target)
    if hash_before is None:
        hash_before = sha256_file(source)
    assert_writes_confined([target], [source])
    record = {
        "source": str(source),
        "target": str(target),
        "operation": operation,
        "hash_before": hash_before,
    }
    log("write-guard source=%s target=%s operation=%s hash-before=%s"
        % (record["source"], record["target"], record["operation"],
           record["hash_before"]))
    return record


def assert_source_hash_unchanged(source, hash_before):
    """Loud failure when the source changed during a writing operation."""
    after = sha256_file(source)
    if after != hash_before:
        raise SafetyRefusal(
            "source hash changed during work (originals sacred): %s "
            "before=%s after=%s" % (source, hash_before, after))
    return after


def temp_sibling(path, suffix=".tmp"):
    """Create a fresh temp file beside `path` for atomic os.replace."""
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    handle = tempfile.NamedTemporaryFile(
        dir=str(target.parent), prefix=target.name + ".", suffix=suffix,
        delete=False)
    handle.close()
    return Path(handle.name)


def atomic_write_bytes(target, data, source=None, operation="atomic_write",
                       hash_before=None, dry_run=False, log=print):
    """Write bytes via temp + os.replace; dry-run returns the full write plan."""
    target = Path(target)
    data = bytes(data)
    plan = {
        "source": str(source) if source is not None else None,
        "target": str(target),
        "operation": operation,
        "hash_before": hash_before,
        "output_bytes": len(data),
        "output_sha256": hashlib.sha256(data).hexdigest(),
        "applied": not dry_run,
    }
    if dry_run:
        return plan
    tmp = temp_sibling(target)
    try:
        with tmp.open("wb") as handle:
            handle.write(data)
            handle.flush()
            os.fsync(handle.fileno())
        plan["guard"] = mutation_guard(source, target, operation,
                                       hash_before=hash_before, log=log)
        os.replace(str(tmp), str(target))
        return plan
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise


def atomic_copy_file(src, target, source=None, operation="atomic_copy",
                     hash_before=None, dry_run=False, log=print):
    """Copy src -> target atomically (temp + os.replace); dry-run plans only."""
    import shutil
    target = Path(target)
    output_sha = sha256_file(src)
    plan = {
        "source": str(source) if source is not None else str(src),
        "target": str(target),
        "operation": operation,
        "hash_before": hash_before,
        "output_bytes": Path(src).stat().st_size,
        "output_sha256": output_sha,
        "applied": not dry_run,
    }
    if dry_run:
        return plan
    tmp = temp_sibling(target)
    try:
        shutil.copyfile(str(src), str(tmp))
        with tmp.open("r+b") as handle:
            os.fsync(handle.fileno())
        plan["guard"] = mutation_guard(source, target, operation,
                                       hash_before=hash_before, log=log)
        os.replace(str(tmp), str(target))
        return plan
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise


def atomic_xlsxwriter(target, builder, source=None, operation="atomic_xlsxwriter",
                      hash_before=None, dry_run=False, log=print):
    """Build an xlsx via XlsxWriter into a temp file, then os.replace.

    `builder(book)` populates the workbook; deterministic created property
    keeps output bytes stable for identical inputs. dry_run builds the exact
    would-be-written bytes in a temp file, computes their hash/size, deletes
    the temp file and returns the full write plan without touching `target`.
    """
    import xlsxwriter
    target = Path(target)
    tmp = temp_sibling(target)
    try:
        book = xlsxwriter.Workbook(str(tmp))
        book.set_properties({"created": DETERMINISTIC_CREATED})
        try:
            builder(book)
        finally:
            book.close()
        plan = {
            "source": str(source) if source is not None else None,
            "target": str(target),
            "operation": operation,
            "hash_before": hash_before,
            "output_bytes": tmp.stat().st_size,
            "output_sha256": sha256_file(tmp),
            "applied": not dry_run,
        }
        if dry_run:
            tmp.unlink(missing_ok=True)
            return plan
        plan["guard"] = mutation_guard(source, target, operation,
                                       hash_before=hash_before, log=log)
        os.replace(str(tmp), str(target))
        return plan
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise


# --------------------------------------------------------------------------
# provenance formatting (Sheet!A1 receipts)
# --------------------------------------------------------------------------

def provenance(sheet, ref):
    """Sheet!A1 receipt, e.g. provenance("Income Statement", "C7").

    ref is a cell ("C7") or a range ("A1:D9"); the sheet name is taken as
    the user sees it (AGENTS.md example keeps it unquoted).
    """
    return "%s!%s" % (sheet, ref)


def cell_ref(row, col):
    """1-based row/col -> Excel cell ref (A1)."""
    letters = ""
    c = col
    while c:
        c, rem = divmod(c - 1, 26)
        letters = chr(65 + rem) + letters
    return "%s%d" % (letters, row)


def range_ref(row1, col1, row2, col2):
    """Excel range ref A1:D9 from 1-based corners (single cell if equal)."""
    start = cell_ref(row1, col1)
    if (row1, col1) == (row2, col2):
        return start
    return "%s:%s" % (start, cell_ref(row2, col2))

# --------------------------------------------------------------------------
# index (absorbed-sheets.json): atomic validated read/write, schema v1
# --------------------------------------------------------------------------

def _iso_date(value, field, where, errors, allow_null=False):
    if value is None:
        if not allow_null:
            errors.append("%s: %s must be an ISO date, got null" % (where, field))
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value)
    try:
        date.fromisoformat(text)
    except ValueError:
        errors.append("%s: %s is not an ISO date (%r)" % (where, field, value))
        return None
    return text


def _check_enum(value, tokens, field, where, errors):
    if value not in tokens:
        errors.append("%s: %s %r not in locked tokens %s"
                      % (where, field, value, "|".join(tokens)))


def _check_str(value, field, where, errors, allow_null=False):
    if value is None and allow_null:
        return
    if not isinstance(value, str) or not value.strip():
        errors.append("%s: %s must be a non-empty string" % (where, field))


def _check_bool(value, field, where, errors):
    if not isinstance(value, bool):
        errors.append("%s: %s must be a boolean" % (where, field))


def _check_number(value, field, where, errors):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        errors.append("%s: %s must be a number" % (where, field))


def validate_sheet_entry(sheet, errors):
    where = "sheet %r" % (sheet.get("id") if isinstance(sheet, dict) else sheet,)
    if not isinstance(sheet, dict):
        errors.append("sheet entry must be an object: %r" % (sheet,))
        return None
    for field in SHEET_FIELDS:
        if field not in sheet:
            errors.append("%s: missing required field %s" % (where, field))
    sheet_id = sheet.get("id")
    if not isinstance(sheet_id, str) or not sheet_id.strip():
        errors.append("%s: id must be a non-empty string" % where)
    _check_str(sheet.get("path"), "path", where, errors)
    _check_str(sheet.get("role"), "role", where, errors)
    _check_str(sheet.get("owner"), "owner", where, errors)
    _check_str(sheet.get("touch_cadence"), "touch_cadence", where, errors)
    _check_str(sheet.get("sha256"), "sha256", where, errors)
    _check_enum(sheet.get("format"), FORMAT_TOKENS, "format", where, errors)
    _check_bool(sheet.get("macros"), "macros", where, errors)
    _check_bool(sheet.get("client_data"), "client_data", where, errors)
    _check_enum(sheet.get("location_class"), LOCATION_TOKENS,
                "location_class", where, errors)
    _check_enum(sheet.get("lock_state"), LOCK_TOKENS, "lock_state", where, errors)
    _check_number(sheet.get("formula_density"), "formula_density", where, errors)
    _check_enum(sheet.get("staleness_status"), STALENESS_TOKENS,
                "staleness_status", where, errors)
    _check_enum(sheet.get("signoff_state"), SIGNOFF_TOKENS,
                "signoff_state", where, errors)
    _check_enum(sheet.get("pii_classification"), PII_TOKENS,
                "pii_classification", where, errors)
    _check_str(sheet.get("engagement_ref"), "engagement_ref", where, errors,
               allow_null=True)
    _check_str(sheet.get("seasonality_tag"), "seasonality_tag", where, errors,
               allow_null=True)
    _iso_date(sheet.get("last_seen"), "last_seen", where, errors)
    _iso_date(sheet.get("last_verified_at"), "last_verified_at", where, errors,
              allow_null=True)
    for field in ("feeds", "fed_by"):
        value = sheet.get(field)
        if value is not None and (not isinstance(value, list)
                                  or not all(isinstance(v, str) for v in value)):
            errors.append("%s: %s must be a list of sheet ids" % (where, field))
    return sheet


def validate_edge_entry(edge, errors):
    where = "edge %r" % (edge,)
    if not isinstance(edge, dict):
        errors.append("edge entry must be an object: %r" % (edge,))
        return
    for field in EDGE_FIELDS:
        if field not in edge:
            errors.append("%s: missing required field %s" % (where, field))
    for field in EDGE_FIELDS:
        value = edge.get(field)
        if field in edge and not isinstance(value, str):
            errors.append("%s: %s must be a string" % (where, field))


def _graph_edges(sheets, edges):
    adj = {}
    for sheet in sheets:
        adj.setdefault(sheet["id"], set())
    for edge in edges:
        adj.setdefault(edge["from_id"], set()).add(edge["to_id"])
        adj.setdefault(edge["to_id"], set())
    for sheet in sheets:
        for fed in sheet.get("feeds") or []:
            adj.setdefault(sheet["id"], set()).add(fed)
        for up in sheet.get("fed_by") or []:
            adj.setdefault(up, set()).add(sheet["id"])
    return adj


def _find_cycle(adj):
    visiting = set()
    done = set()
    stack = []

    def dfs(node, path):
        if node in done:
            return None
        if node in visiting:
            cycle = path[path.index(node):] + [node]
            return " -> ".join(cycle)
        visiting.add(node)
        path.append(node)
        for nxt in sorted(adj.get(node, ())):
            found = dfs(nxt, path)
            if found:
                return found
        path.pop()
        visiting.discard(node)
        done.add(node)
        return None

    for node in sorted(adj):
        found = dfs(node, [])
        if found:
            return found
    return None


def validate_index(data):
    """Validate index data against schema v1 -> (errors, warnings).

    errors refuse loading (missing fields, bad refs, cycles); warnings do not
    (orphans / isolated nodes warn, never error).
    """
    errors = []
    warnings = []
    if not isinstance(data, dict):
        return ["index must be an object"], warnings
    version = data.get("version")
    if version not in (1, INDEX_VERSION):
        errors.append("version must be 1 or %d, got %r" % (INDEX_VERSION, version))
    sheets = data.get("sheets")
    edges = data.get("edges")
    if not isinstance(sheets, list):
        errors.append("sheets must be a list")
        sheets = []
    if not isinstance(edges, list):
        errors.append("edges must be a list")
        edges = []
    cleaned = []
    for sheet in sheets:
        cleaned.append(validate_sheet_entry(sheet, errors))
    sheets = [s for s in cleaned if isinstance(s, dict)]
    for edge in edges:
        validate_edge_entry(edge, errors)
    edges = [e for e in edges if isinstance(e, dict)]
    ids = [s.get("id") for s in sheets if isinstance(s.get("id"), str)]
    if len(set(ids)) != len(ids):
        seen = set()
        for sheet_id in ids:
            if sheet_id in seen:
                errors.append("duplicate sheet id %r" % sheet_id)
            seen.add(sheet_id)
    known = set(ids)
    for sheet in sheets:
        sheet_id = sheet.get("id")
        for field in ("feeds", "fed_by"):
            for ref in sheet.get(field) or []:
                if ref not in known:
                    errors.append("sheet %r: %s references unknown sheet %r"
                                  % (sheet_id, field, ref))
    for edge in edges:
        for field in ("from_id", "to_id"):
            ref = edge.get(field)
            if ref not in known:
                errors.append("edge %r: %s references unknown sheet %r"
                              % (edge.get("from_id"), field, ref))
    adj = _graph_edges(sheets, edges)
    cycle = _find_cycle(adj)
    if cycle:
        errors.append("cycle detected: %s" % cycle)
    incident = set()
    for edge in edges:
        incident.add(edge.get("from_id"))
        incident.add(edge.get("to_id"))
    feed_refs = set()
    for sheet in sheets:
        feed_refs.update(sheet.get("feeds") or [])
        feed_refs.update(sheet.get("fed_by") or [])
    for sheet in sheets:
        sheet_id = sheet.get("id")
        feeds = sheet.get("feeds") or []
        fed_by = sheet.get("fed_by") or []
        if (sheet_id not in incident and sheet_id not in feed_refs
                and not feeds and not fed_by):
            warnings.append("isolated node (no edges): %s" % sheet_id)
    return errors, warnings


def load_index(path="absorbed-sheets.json"):
    """Read + validate the index; refuse on schema errors.

    Orphan/isolated-node warnings print to stderr and do not refuse. Returns
    the parsed dict on success; raises IndexValidationError listing errors.
    """
    path = Path(path)
    try:
        raw = path.read_text(encoding="utf-8")
    except FileNotFoundError:
        raise IndexValidationError("index not found: %s" % path)
    except (OSError, UnicodeDecodeError) as exc:
        raise IndexValidationError("index unreadable: %s (%s)" % (path, exc))
    try:
        data = json.loads(raw)
    except ValueError as exc:
        raise IndexValidationError("index is not valid JSON: %s (%s)" % (path, exc))
    errors, warnings = validate_index(data)
    for warning in warnings:
        print("index warning: %s" % warning, file=sys.stderr)
    if errors:
        raise IndexValidationError("; ".join(errors))
    return data


def save_index(path, data):
    """Validate then atomically write the index (tmp + os.replace).

    Refuses on schema errors before touching disk; the previous index stays
    intact when validation fails.
    """
    path = Path(path)
    errors, warnings = validate_index(data)
    for warning in warnings:
        print("index warning: %s" % warning, file=sys.stderr)
    if errors:
        raise IndexValidationError("; ".join(errors))
    payload = json.dumps(data, indent=2, sort_keys=False) + "\n"
    directory = path.parent if str(path.parent) else Path(".")
    directory.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(dir=str(directory), prefix=".absorbed-", suffix=".tmp")
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(payload)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, path)
    except BaseException:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise
    return path
