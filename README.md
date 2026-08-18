# Excel VBA AI Agent

A local AI engineering environment for Excel documents. Inspect, build,
edit, debug, and test both the VBA layer and the workbook frontend (cells,
formulas, tables, named ranges, shapes, pivots, charts) — under Git version
control, with a propose → approve → apply → verify ceremony, automatic
backups, and macro testing on scratch copies.

Built to be driven by [Claude Code](https://claude.com/claude-code) in VS
Code: the agent reads this repo's rules (CLAUDE.md) and operates the tools
on your behalf. Every change to a workbook is proposed as a diff, applied
only after your explicit approval, and verified byte-for-byte afterwards.

## ⚠️ Safety — Rule #1

**NEVER work on your original file. Always place a COPY of your workbook in
`workbooks/` — your master stays outside this project, untouched.**

The tool takes automatic timestamped backups before every operation, but
backups live inside the project folder and are not a substitute for your own
master copy kept elsewhere. Every write requires your explicit approval.
No warranty — see LICENSE.

## Requirements

- **Windows** (10 or 11). Not macOS, not Linux — no workaround exists.
- **Desktop Microsoft Excel** installed (tested with Microsoft 365).
  Excel Online does not work.
- **Python 3.10+**
- **Git**
- One manual, one-time Excel setting: File → Options → Trust Center →
  Trust Center Settings → Macro Settings → check **"Trust access to the
  VBA project object model"**. The environment check will tell you if
  this is needed.

## Quick start

**Fastest path (with Claude Code):** open an empty folder in VS Code,
start Claude Code, and say:

> Clone https://github.com/TheSardOz/Excel-VBA-AI-Agent.git into this
> folder, read its CLAUDE.md and README, and set up my environment.

The agent will create the venv, install dependencies, run the environment
checks, and guide you through the one manual Trust Center step.

**Manual path:**

```
git clone https://github.com/TheSardOz/Excel-VBA-AI-Agent.git
cd Excel-VBA-AI-Agent
py -3.10 -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python tools\check_environment.py
```

All checks green → drop a **COPY** of a workbook into `workbooks/` and ask
the agent to export it, or run the tools directly:

```
.venv\Scripts\python tools\inspect.py "workbooks\YourCopy.xlsm"
.venv\Scripts\python tools\export.py "workbooks\YourCopy.xlsm" --is-copy
```

`--is-copy` is required on a workbook's first export: it is you confirming
Rule #1, that the file in `workbooks/` is a copy and not your only original.

## What it can do

- **Export** a workbook's entire VBA project to Git-diffable text
  (modules, classes, forms, worksheet/workbook code) with byte-verified
  round trips
- **Inspect the frontend**: sheets, cells, formulas, named ranges, tables,
  shapes with their button→macro wiring, pivot table recipes (source,
  fields, aggregations), slicers, chart series
- **Edit both layers through one ceremony**: changes are packaged as
  change-sets, proposed as diffs, applied only after approval, and
  verified against the approved diff — VBA and frontend edits can travel
  in one atomic change-set
- **Test**: run approved macros on scratch copies under a strict policy
  (named procedures only, never the original, every run logged) and
  compare outputs cell-for-cell
- **Build documents from scratch**: create workbooks, write formulas,
  add VBA, wire buttons — `tests/test_builder.py` is the end-to-end demo,
  creating a workbook from nothing, adding a module and a wired button,
  and reading it all back through the inspector
- **Recover**: automatic backups before every write; Git history of all
  exported source; any applied change-set records its backup path

## Honest limitations

- The agent reads code precisely but does **not** deeply model runtime
  logic. You review every proposal as the senior developer — that is the
  designed division of labor, not a temporary gap.
- UserForm design editing (layout, controls) is not supported. Reading
  form code is; the .frx binary layer is opaque by nature.
- No unattended operation. Every write requires explicit approval, by
  design, permanently.
- COM automation is inherently slow — every operation drives a real Excel
  instance. Warm-session reuse mitigates this (measured ~17% faster on a
  full propose-and-apply cycle than booting Excel per step), but this will
  never feel like editing text files.
- Known Excel/VBE quirks (project-wide identifier casing, formula
  evaluation under manual calculation, module export artifacts) are
  documented as constraints in CLAUDE.md and defended against — not
  "fixed", because they are Excel's behavior, not this tool's.
- Tested so far: Windows 10, Microsoft 365 Excel, Python 3.10.

## How it works

- `CLAUDE.md` — the agent's rulebook: workflow rules, write-safety rules,
  macro policy, style rules, and the accumulated catalogue of discovered
  Excel/COM constraints. This file is the project's institutional memory.
- `tools/` — the Python toolset (COM session layer, exporters, inspectors,
  writers, change-set ceremony, macro runner, builder primitives)
- `changes/` — change-sets: pending proposals and the applied record with
  verification stamps and backup paths
- `vba/`, `metadata/` — per-workbook exported source and structure
  snapshots (Git-tracked, values redacted by default)
- `workbooks/`, `backups/` — your working copies and automatic backups
  (both gitignored)

## License

MIT — see LICENSE.
