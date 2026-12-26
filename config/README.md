# config/ — settings as variable NAMES, never values

Convention: this directory holds **variable names**, never values. A setting
enters code as the name of an environment variable; its value comes only from
the environment at run time, never from a file in git.

v1 needs no settings beyond:

- `EXCEL_REDACT_SALT` — a NAME only. redact_export hashes identifier columns
  with the salt from this environment variable; unset means refuse loudly,
  never silently. No default value is stored here or anywhere in the repo.
- `EXCEL_SMART_RUN_DATE` — run clock NAME only. za_date resolves year-less
  `DD.MM` dates against this ISO `YYYY-MM-DD` run date (current-or-adjacent
  month quarantines, never guesses the year); unset defaults to date.today().
  Lanes freeze it via the environment so year-less rows are deterministic.
  No default value is stored here or anywhere in the repo.
