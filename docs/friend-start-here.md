# Start here

This is your copy of the **Excel smart tool** — a toolbox of small, careful
programs that read, check and audit Excel workbooks. It answers questions
about a workbook ("what sheets does it have?", "does this total add up?",
"what changed between two versions?"), and it is built to **never edit your
originals**: everything that writes, writes to a fresh copy.

## What you need

- Python 3.10 or newer (python.org — tick "Add to PATH" during install)
- Two add-on libraries: open `Command Prompt` and run
  `pip install openpyxl xlsxwriter`

## First check (do this once after extracting)

Open a Command Prompt in this folder and run:

    python tests\run_checks.py

You should see it build its practice files and end with
`run_checks: PASS`. That is the tool proving its own safety rails on your
machine. If it does not end in PASS, see "When something looks wrong" below.

## Asking it things

    python xl.py <command> --help          ← every command explains itself

Useful starters:

    python smart-functions\index_scan.py "C:\path\to\book.xlsx"
        — map a workbook: sheets, sizes, headers, external links
    python smart-functions\qa_readonly.py "C:\path\to\book.xlsx" sheets
        — list sheets (flags hidden/protected)
    python smart-functions\qa_report.py "C:\path\to\book.xlsx"
        — a one-page quality report on a workbook
    python smart-functions\reconcile_totals.py mydb.sqlite "C:\path\to\book.xlsx"
        — check that declared totals actually add up

Every answer carries its provenance (sheet and cell), and anything the tool
cannot parse is quarantined and reported — never guessed, never silently
dropped.

## When something looks wrong

Run the doctor and send Dylan the file it points at:

    python smart-functions\doctor.py "C:\path\to\the\workbook.xlsx"

The doctor writes a small diagnostic file (structure facts only — never cell
contents) and prints exactly where it saved it. Send that file to Dylan
(WhatsApp or email) together with one line in your own words about what you
expected and what happened. That is the whole report — Dylan turns it into
the fix.

## About AI features

Your copy works fully on its own, with no internet and no AI account. If
Dylan later hands you a small `piggyback.env` file, an optional AI helper
layer can use that connection — and if it is ever switched off, the tool
keeps working exactly as before, just without the AI extras.

## The one rule

The tool never edits your original file. Derived copies land next to it as
new files. If anything ever appears to change your original, stop and tell
Dylan — that is a bug of the highest priority.
