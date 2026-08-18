# Excel AI Engineering Environment

A local AI engineering environment for Excel documents: **inspect, build, edit,
debug and test both VBA and the workbook frontend under Git**, with a
propose → approve → apply → verify workflow, automatic backups, and macro
testing on scratch copies.

It treats a workbook as an application rather than a document. The VBA is source
code; the sheets, formulas, names, tables, shapes, pivots, slicers and charts are
equally part of the program. Both halves are read, diffed and changed under the
same ceremony, so a change to a macro and a change to the formula it reads travel
together and are verified together.

Everything runs locally against your own Excel via COM. Nothing is uploaded.

---

## What it does

**Inspect.** Enumerate worksheets, used ranges, named ranges and tables; read
cells with their formulas, `.Formula2`, number formats and spill state; walk
every shape — including the ones nested inside groups that `Worksheet.Shapes`
never shows you — with the macro each button is wired to; capture pivot recipes,
slicer-to-pivot graphs, and chart series bindings.

**Export.** Write the whole VBA project out as text under `vba/<WorkbookName>/`
so it diffs in Git, and the workbook's structure as redacted JSON under
`metadata/`. Re-exports skip components whose code has not changed.

**Edit.** Change VBA and the frontend through change-sets: a reviewable JSON
file carrying the edits and the diff they are predicted to produce. Nothing is
written until you approve, and after the write the produced diff must equal the
approved one exactly or the whole change stops.

**Build.** Create a workbook from nothing, add modules, write formulas, add
buttons wired to macros — through the same ceremony.

**Test.** Run named, individually approved macros against a scratch copy in a
temp directory, with a before/after snapshot of what changed. Never against the
file in `workbooks/`.

---

## Safety model

The rules exist because each of them was learned from something that went wrong.
They are stated in full in [CLAUDE.md](CLAUDE.md); the shape of them:

- **Read by default.** Writable opens are explicit, backed up first, and scoped.
- **No silent writes.** Every modification goes through propose → approve →
  apply, and approval of one change is never approval of the next.
- **Verification is the point.** The diff a write produces is compared against
  the diff that was approved. A mismatch is a stop-everything event: report, do
  not retry, do not fix forward. The pre-write backup is the way back.
- **Macros stay dead** unless six separate conditions all hold — named
  procedures, approved this session, code read and exported first, on a scratch
  copy, nothing network-touching, and every run reported.
- **Never commit cell values.** Tracked metadata is redacted on every path.
- **No orphaned processes.** Every Excel the tools start is quit, released, and
  its PID verified gone.

---

## Requirements

- Windows with Microsoft Excel installed (this drives Excel through COM)
- Python **3.10+**
- `pywin32` (see `requirements.txt`)
- Trust Center → **Trust access to the VBA project object model** enabled.
  This is a manual setting; the tools detect it and tell you, but will never
  change it for you.

## Setup

```
py -3.10 -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
.venv\Scripts\python.exe tools\check_environment.py
```

`check_environment.py` verifies the Python version, the COM bridge, that Excel
starts and quits cleanly, and whether the VBA object model is reachable.

## Getting started

Drop a workbook (`.xlsm`, `.xlsb` or `.xls`) into `workbooks/`, then:

```
.venv\Scripts\python.exe tools\inspect.py "workbooks\YourFile.xlsm"
.venv\Scripts\python.exe tools\export.py "workbooks\YourFile.xlsm"
```

`inspect.py` prints the structure and writes redacted JSON to `metadata/`.
`export.py` backs the workbook up, inspects it, and exports its VBA to
`vba/<WorkbookName>/`. Both are read-only with respect to the workbook.

To change something, build a change-set, then:

```
.venv\Scripts\python.exe tools\propose.py "workbooks\YourFile.xlsm" changes\pending\my-change.json
.venv\Scripts\python.exe tools\apply.py changes\pending\my-change.json --approved
```

`propose.py` writes nothing and shows both diffs. `apply.py` refuses without
`--approved`, and on success moves the change-set to `changes/applied/` with a
result stamp. It never commits — it prints the commit command so you see the
verification result first.

## Layout

```
workbooks/      your workbooks                        (gitignored)
vba/            exported VBA source, per workbook     (tracked)
metadata/       workbook structure as JSON, redacted  (tracked)
changes/        change-sets: pending and applied      (tracked)
backups/        timestamped copies                    (gitignored)
captures/       range captures, hold real values      (gitignored)
logs/           macro run logs                        (gitignored)
tools/          the tool library
tests/          the test suite
docs/guides/    usage guide
```

## Tests

```
.venv\Scripts\python.exe tests\test_entrypoints.py
.venv\Scripts\python.exe tests\test_session.py
.venv\Scripts\python.exe tests\test_builder.py
.venv\Scripts\python.exe tests\test_warm_session.py
```

Suites that need a workbook build their own scratch copy or skip cleanly, so a
fresh clone with an empty `workbooks/` still runs green. `test_builder.py` is
the end-to-end smoke test: it creates a workbook from nothing, adds a wired
button, and reads it back through the inspector.

## Working with an AI agent

[CLAUDE.md](CLAUDE.md) is the operating contract — the hard rules, the
write-safety and frontend-safety rules, the macro policy, the VBA style rules,
and the full list of discovered COM constraints. If you point an agent at this
repository, that file is what it should read first.
