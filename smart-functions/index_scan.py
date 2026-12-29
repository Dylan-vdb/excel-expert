#!/usr/bin/env python3
"""index_scan — scan workbook structure into the absorbed-sheets index (S9 §1).

    python smart-functions/index_scan.py <workbook...> [--index absorbed-sheets.json]

Read-only on workbooks. Per workbook: sheet names, used ranges, header row
detection, formula count + formula_density, external links, defined names,
macro presence (vbaProject in the zip), date1904 flag, lock_state heuristic
(cloud-synced path -> cloud_sync; OS file lock -> locked). Matches index
entries by path -> keeps id; new workbooks mint a slug; stamps sha256 +
last_seen. Metadata only — cell contents never enter the index or the report.
"""
import argparse
import os
import sys
from pathlib import Path

from common import (SafetyRefusal, assert_writes_confined, cell_ref,
                    classify_format, count_formulas, detect_1904,
                    formula_density, load_index, open_csv, open_readonly,
                    range_ref, save_index, sha256_file, vba_project_present,
                    zip_namelist)

CLOUD_MARKERS = ("onedrive", "dropbox", "sharepoint", "gdrive", "icloud",
                 "googledrive", "cloud")


def slug_from_path(path):
    """Stable sheet-id slug minted from the workbook path (kept stable)."""
    stem = Path(path).stem
    cleaned = []
    prev_dash = False
    for ch in stem.lower():
        if ch.isalnum():
            cleaned.append(ch)
            prev_dash = False
        elif not prev_dash:
            cleaned.append("_")
            prev_dash = True
    slug = "".join(cleaned).strip("_")
    return slug or "workbook"


def unique_slug(base, taken):
    slug = base
    counter = 2
    while slug in taken:
        slug = "%s-%d" % (base, counter)
        counter += 1
    return slug


# --------------------------------------------------------------------------
# location / lock heuristics (operationalize copy-then-work)
# --------------------------------------------------------------------------

def location_class(path):
    text = str(path).lower()
    if "onedrive" in text or "sharepoint" in text:
        return "onedrive"
    if "dropbox" in text:
        return "dropbox"
    if text.startswith("\\\\") or text.startswith("//"):
        return "network"
    return "local"


def cloud_synced(path):
    text = str(path).lower()
    return any(marker in text for marker in CLOUD_MARKERS)


def detect_os_lock(path):
    """OS file lock -> True. Best effort; never raises, never writes."""
    try:
        if os.name == "nt":
            import ctypes
            GENERIC_WRITE = 0x40000000
            FILE_SHARE_READ = 0x00000001
            FILE_SHARE_WRITE = 0x00000002
            OPEN_EXISTING = 3
            handle = ctypes.windll.kernel32.CreateFileW(
                str(path), GENERIC_WRITE,
                FILE_SHARE_READ | FILE_SHARE_WRITE, None, OPEN_EXISTING, 0, None)
            if not handle or handle == -1:
                if ctypes.GetLastError() == 32:  # ERROR_SHARING_VIOLATION
                    return True
                return False
            ctypes.windll.kernel32.CloseHandle(handle)
            return False
        fd = os.open(str(path), os.O_RDWR)
        os.close(fd)
        return False
    except PermissionError:
        return True
    except OSError:
        return False
    except Exception:
        return False


def lock_state(path):
    if cloud_synced(path):
        return "cloud_sync"
    if detect_os_lock(path):
        return "locked"
    return "clean"


# --------------------------------------------------------------------------
# structure inventory
# --------------------------------------------------------------------------

def detect_header_row(ws, cap_rows=25):
    """First row from the sheet top that reads as a header block.

    A candidate qualifies when it holds >= 2 non-empty cells, >= 2 distinct
    string cells, the string values are unique, and strings are at least half
    the non-empty cells. Returns the 1-based row number or None.
    """
    min_row = ws.min_row or 1
    max_row = ws.max_row
    if max_row is None:
        return None
    max_col = ws.max_column or 1
    last = min(min_row + cap_rows - 1, max_row)
    for r in range(min_row, last + 1):
        values = []
        for c in range(1, max_col + 1):
            try:
                cell = ws.cell(row=r, column=c)
            except Exception:
                continue
            if cell is None or cell.value is None:
                continue
            values.append(cell)
        if len(values) < 2:
            continue
        strings = [cell for cell in values if cell.data_type == "s"]
        texts = [str(cell.value) for cell in strings]
        if len(strings) < 2:
            continue
        if len(set(texts)) != len(texts):
            continue
        if len(strings) * 2 < len(values):
            continue
        return r
    return None


def sheet_inventory(workbook):
    rows = []
    for ws in workbook.worksheets:
        try:
            used = ws.calculate_dimension()
        except Exception:
            used = "%s:%s" % (cell_ref(ws.min_row or 1, ws.min_column or 1),
                              cell_ref(ws.max_row or 1, ws.max_column or 1))
        header = detect_header_row(ws)
        col_names = []
        if header is not None:
            max_col = ws.max_column or 1
            for c in range(1, max_col + 1):
                try:
                    cell = ws.cell(row=header, column=c)
                except Exception:
                    continue
                if cell is not None and cell.value is not None:
                    col_names.append(str(cell.value))
        # formula count for this sheet
        fc = 0
        ne = 0
        for row in ws.iter_rows():
            for cell in row:
                if cell is None or cell.value is None:
                    continue
                ne += 1
                if cell.data_type == "f":
                    fc += 1
        hidden = getattr(ws, "sheet_state", "visible") != "visible"
        protected = bool(getattr(ws, "protection", None) and getattr(ws.protection, "sheet", False))
        visibility = "hidden" if hidden else "visible"
        if protected:
            visibility = visibility + "+protected"
        rows.append({"name": ws.title, "visibility": visibility,
                     "used_range": used, "header_row": header,
                     "column_names": col_names, "formula_count": fc,
                     "external_links": []})
    return rows


def defined_name_list(workbook):
    names = []
    for key in workbook.defined_names:
        entry = workbook.defined_names[key]
        ref = getattr(entry, "attr_text", None) or getattr(entry, "value", "")
        scope = getattr(entry, "localSheetId", None)
        names.append({"name": key, "ref": ref, "sheet_scope": scope})
    return names


# --------------------------------------------------------------------------
# external links (log unresolved; never silently substitute)
# --------------------------------------------------------------------------

def _rels_targets(zf, rels_name, base_dir):
    targets = []
    try:
        xml = zf.read(rels_name).decode("utf-8", "replace")
    except KeyError:
        return targets
    import re
    for match in re.finditer(r'Target="([^"]+)"', xml):
        target = match.group(1)
        resolved = (base_dir / target).resolve()
        targets.append({"target": target, "resolved": str(resolved),
                        "exists": resolved.is_file()})
    return targets


def external_links(path):
    """Package external-link parts plus their targets; each with existence."""
    links = []
    try:
        zf_names = zip_namelist(path)
    except Exception:
        return links
    import zipfile
    try:
        with zipfile.ZipFile(str(path)) as zf:
            ext_dir = "xl/externalLinks/"
            for name in zf_names:
                if not name.startswith(ext_dir) or not name.endswith(".xml"):
                    continue
                if "/_rels/" in name:
                    continue
                rels_name = "xl/externalLinks/_rels/%s.rels" % Path(name).name
                base = Path(path).parent / "xl" / "externalLinks"
                links.extend(_rels_targets(zf, rels_name, base))
    except Exception:
        pass
    return links


def formula_external_refs(workbook):
    """Distinct external workbook names referenced by formulas, e.g. [budget.xlsx]."""
    import re
    refs = set()
    for ws in workbook.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell is None or cell.value is None:
                    continue
                text = str(cell.value)
                for match in re.finditer(r"\[([^\]]+)\]", text):
                    refs.add(match.group(1))
    return sorted(refs)


def unresolved_external(links, formula_refs, workbook_dir):
    unresolved = []
    for link in links:
        if not link["exists"]:
            unresolved.append(link["target"])
    for ref in formula_refs:
        candidate = (workbook_dir / ref)
        if not candidate.is_file():
            unresolved.append(ref)
    return sorted(set(unresolved))



def xlsb_zip_inventory(path):
    """Metadata-only zip inventory for .xlsb (openpyxl cannot read it)."""
    import re
    import zipfile
    with zipfile.ZipFile(str(path)) as zf:
        names = zf.namelist()
        try:
            wbxml = zf.read("xl/workbook.xml").decode("utf-8", "replace")
        except KeyError:
            wbxml = ""
        sheets = re.findall(r'<sheet[^>]*name="([^"]+)"', wbxml)
        defined = re.findall(r'<definedName name="([^"]+)">([^<]*)</definedName>', wbxml)
        date1904 = 'date1904="1"' in wbxml or "date1904=\"true\"" in wbxml
    links = []
    try:
        links = external_links(path)
    except Exception:
        links = []
    refs = []
    scan = {
        "format": "xlsb", "sheets": [{"name": s, "visibility": "visible",
                                      "used_range": "n/a", "header_row": None,
                                      "column_names": [], "formula_count": None,
                                      "external_links": [], "scan_date": None}
                                     for s in sheets],
        "formulas": None, "non_empty": None, "formula_density": 0.0,
        "macros": vba_project_present(path), "date1904": date1904,
        "defined_names": [{"name": n, "ref": r, "sheet_scope": None}
                          for n, r in defined],
        "external_links": links, "unresolved": [l["target"] for l in links if not l["exists"]],
        "xlsb_metadata_only": True,
    }
    return scan


# --------------------------------------------------------------------------
# index entry assembly
# --------------------------------------------------------------------------

def new_entry_defaults(path, digest):
    stem = Path(path).stem
    return {
        "role": stem,
        "owner": "unset",
        "touch_cadence": "unknown",
        "feeds": [],
        "fed_by": [],
        "client_data": False,
        "signoff_state": "draft",
        "staleness_status": "fresh",
        "engagement_ref": None,
        "seasonality_tag": None,
        "pii_classification": "none",
        "last_verified_at": None,
    }


def stamp_entry(entry, path, digest, scan):
    entry["path"] = str(Path(path).resolve())
    entry["sha256"] = digest
    entry["last_seen"] = scan["today"]
    entry["format"] = scan["format"]
    entry["macros"] = scan["macros"]
    entry["formula_density"] = scan["formula_density"]
    entry["lock_state"] = scan["lock_state"]
    entry["location_class"] = scan["location_class"]
    entry["sheets"] = scan.get("sheets", [])


def scan_workbook(path, today):
    """Inventory one workbook -> scan dict (metadata only)."""
    path = Path(path)
    token = classify_format(path)
    scan = {"format": token, "path": str(path.resolve()), "today": today}
    if token == "csv":
        handle, reader = open_csv(path)
        rows = list(reader)
        handle.close()
        header = rows[0] if rows else []
        scan["sheets"] = [{"name": path.stem,
                           "visibility": "visible",
                           "used_range": range_ref(1, 1, len(rows), max(len(header), 1)),
                           "header_row": 1 if header else None,
                           "column_names": [str(h) for h in header if h is not None],
                           "formula_count": 0,
                           "external_links": [],
                           "scan_date": today}]
        scan["formulas"] = 0
        scan["non_empty"] = sum(1 for row in rows for c in row if c not in (None, ""))
        scan["external_links"] = []
        scan["unresolved"] = []
        scan["defined_names"] = []
        scan["macros"] = False
        scan["date1904"] = False
        scan["lock_state"] = lock_state(path)
        scan["location_class"] = location_class(path)
        scan["formula_density"] = 0.0
        return scan
    if token == "xlsb":
        scan.update(xlsb_zip_inventory(path))
        scan["lock_state"] = lock_state(path)
        scan["location_class"] = location_class(path)
        return scan
    wb = open_readonly(path)
    try:
        scan["sheets"] = sheet_inventory(wb)
        for sh in scan["sheets"]:
            sh["scan_date"] = today
        # per-sheet external links (same list for all sheets; metadata only)
        links = external_links(path)
        for sh in scan["sheets"]:
            sh["external_links"] = links
        formulas, non_empty = count_formulas(wb)
        scan["formulas"] = formulas
        scan["non_empty"] = non_empty
        scan["formula_density"] = formula_density(wb)
        scan["macros"] = vba_project_present(path)
        scan["date1904"] = detect_1904(wb)
        scan["defined_names"] = defined_name_list(wb)
        links = external_links(path)
        refs = formula_external_refs(wb)
        scan["external_links"] = links
        scan["unresolved"] = unresolved_external(links, refs, path.parent)
    finally:
        wb.close()
    scan["lock_state"] = lock_state(path)
    scan["location_class"] = location_class(path)
    return scan


def print_report(path, scan):
    print("index_scan: %s" % path)
    print("  format: %s" % scan["format"])
    for sheet in scan["sheets"]:
        header = sheet.get("header_row")
        name = sheet.get("name", sheet.get("sheet"))
        used = sheet.get("used_range", sheet.get("used"))
        line = "  sheet %s used %s visibility %s" % (name, used, sheet.get("visibility", "visible"))
        if header:
            line += " header_row %d" % header
        else:
            line += " header_row none"
        print(line)
    density = scan["formula_density"]
    if scan["formulas"] is None:
        print("  formulas n/a (metadata-only zip inventory)")
    else:
        print("  formulas %d / non-empty %d density %.6f"
              % (scan["formulas"], scan["non_empty"], density))
    links = scan["external_links"]
    print("  external links %d unresolved %d"
          % (len(links), len(scan["unresolved"])))
    for target in scan["unresolved"]:
        print("  unresolved external link %s" % target)
    names = scan["defined_names"]
    print("  defined names %d" % len(names))
    for name in names[:20]:
        print("  defined name %s -> %s" % (name["name"], name["ref"]))
    print("  macros %s" % ("true" if scan["macros"] else "false"))
    print("  date1904 %s" % ("true" if scan["date1904"] else "false"))
    print("  lock_state %s" % scan["lock_state"])


def run(args):
    workbooks = [Path(p) for p in args.workbooks]
    index_path = Path(args.index)
    import datetime as _dt
    today = _dt.date.today().isoformat()
    try:
        data = load_index(index_path)
    except Exception:
        data = {"version": 2, "sheets": [], "edges": []}
    sheets = data.setdefault("sheets", [])
    data.setdefault("version", 2)
    data.setdefault("edges", [])
    taken = {s.get("id") for s in sheets if isinstance(s, dict)}
    failures = 0
    for path in workbooks:
        try:
            scan = scan_workbook(path, today)
        except SafetyRefusal as exc:
            print("index_scan: refused %s (%s)" % (path, exc), file=sys.stderr)
            failures += 1
            continue
        except Exception as exc:  # unreadable workbook: report, keep scanning
            print("index_scan: error %s (%s)" % (path, exc), file=sys.stderr)
            failures += 1
            continue
        resolved = str(path.resolve())
        entry = None
        for candidate in sheets:
            if isinstance(candidate, dict) and str(Path(candidate.get("path", "")).resolve()) == resolved:
                entry = candidate
                break
        digest = sha256_file(path)
        if entry is None:
            base = slug_from_path(path)
            slug = unique_slug(base, taken)
            entry = new_entry_defaults(path, digest)
            entry["id"] = slug
            sheets.append(entry)
            taken.add(slug)
            action = "minted slug %s" % slug
        else:
            action = "matched keeps id %s" % entry.get("id")
        stamp_entry(entry, path, digest, scan)
        print_report(path, scan)
        print("  index: %s sha256 %s last_seen %s" % (action, digest[:12], today))
        if scan.get("xlsb_metadata_only"):
            print("  xlsb metadata-only zip inventory (openpyxl cannot read .xlsb)")
    originals = [str(p.resolve()) for p in workbooks]
    assert_writes_confined([str(index_path.resolve())], originals)
    save_index(index_path, data)
    if failures:
        print("index_scan: %d workbook(s) failed" % failures, file=sys.stderr)
        return 1
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="index_scan")
    parser.add_argument("workbooks", nargs="+", help="workbook paths to scan")
    parser.add_argument("--index", default="absorbed-sheets.json",
                        help="index to update (default: absorbed-sheets.json)")
    args = parser.parse_args(argv)
    args.fn = run
    return args.fn(args)


if __name__ == "__main__":
    raise SystemExit(main())
