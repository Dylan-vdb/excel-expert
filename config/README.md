# config/ — settings as variable NAMES, never values

Convention: this directory holds **variable names**, never values. A setting
enters code as the name of an environment variable; its value comes only from
the environment at run time, never from a file in git.

v1 needs no settings beyond:

- `EXCEL_REDACT_SALT` — a NAME only. redact_export hashes identifier columns
  with the salt from this environment variable; unset means refuse loudly,
  never silently. No default value is stored here or anywhere in the repo.
