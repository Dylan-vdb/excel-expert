# View spec schema v1

`derive_refresh.py` consumes a view-spec JSON file with this schema:

```json
{
  "version": 1,
  "sheets": ["Income Statement"],
  "columns": {"Income Statement": [0, 1, 4]}
}
```

- `version`: must be 1.
- `sheets`: array of sheet names carried into the derived view, order preserved.
- `columns` (optional): object mapping sheet name to array of 0-based column indices to keep; absent means every column of that sheet.

Unknown sheets or out-of-range columns refuse. Formula cells are written as formulas so the fresh copy recomputes on open.