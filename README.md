# excel-expert

The Excel expert: a progressively smarter `xl` CLI. Starts as a deterministic proxy over
Python's Excel stack (openpyxl), gains smarter commands through feature-factory runs on
Prime Agent (free compute).

## Doctrine

- v0 commands are deterministic proxies: they wrap openpyxl/pandas, read real workbooks,
  and never guess.
- Each factory run adds one command (or upgrades one) with tests; the verify gate is pytest.
- Smart (scoped-LLM) commands arrive later behind the same gate: LLM proposes, code verifies.

## Layout

- `xl.py` — the CLI
- `tests/` — pytest suite (verify gate: `python -m pytest -q`)
- `tasks/` — feature queue; one file per run id, consumed by `tools/resolve_task.py`
- `.factory.json` — feature-factory operator config (resolve / verify)

## Running a feature

Interactive: `/skill:feature --autonomous <task-id>` in a Prime session (adapter installed
or loaded via `--skill`).

Unattended (starts its own Prime daemon on a fresh socket):

```sh
GH_TOKEN=... FACTORY_PUBLISHING_IDENTITY=Dylan-vdb \
  node <adapter>/bin/launch.js --cwd C:/Code/excel-expert \
  --skill <adapter>/skills/feature/SKILL.md -- --autonomous <task-id>
```

Stop a run with the `stop` command the launcher prints.
