# Usage guide

How to actually do things with this environment. The *rules* live in
[CLAUDE.md](../../CLAUDE.md); this is the how-to.

---

## 1. Inspecting a workbook

Read-only, always safe.

```
.venv\Scripts\python.exe tools\inspect.py "workbooks\YourFile.xlsm"
.venv\Scripts\python.exe tools\inspect.py "workbooks\YourFile.xlsm" --all-shapes
.venv\Scripts\python.exe tools\inspect.py "workbooks\YourFile.xlsm" --range "Sheet1!A1:D20"
```

You get worksheets (including hidden and very hidden), named ranges, tables,
formula counts, and — this is the part most tooling misses — the **objects**:
every shape with its `OnAction` macro, pivot recipes, slicer caches with the
pivots they drive, and chart series formulas.

Two things worth knowing when you read the output:

- **Shape counts differ on purpose.** `shape_count` is Excel's own top-level
  count; `shape_count_total` is the recursive one. Buttons commonly live inside
  groups, where `Worksheet.Shapes` cannot see them.
- **`top_left_cell` is only meaningful for a top-level shape.** A grouped shape
  reports its *group's* anchor cell, not its own.

The structure is written to `metadata/<name>-structure.json`, **always
redacted** — no cell values, no slicer items, no pivot record counts. Add
`--with-values` to also write an unredacted copy to `metadata/local/`, which is
gitignored.

## 2. Exporting the VBA

```
.venv\Scripts\python.exe tools\export.py "workbooks\YourFile.xlsm"
```

Backs the workbook up first, inspects it, then exports every VBA component to
`vba/<WorkbookName>/`. Re-running with no change leaves `git status` clean —
if it does not, something has regressed.

Exports are incremental: a component whose exported file already holds its
current code is skipped, by content hash. `--full-export` forces everything.

## 3. Changing something

A change-set is one approved unit of work: a JSON file naming the workbook, the
edits, and the diff those edits are predicted to produce.

**VBA edits** — `replace_procedure`, `replace_module_code`, `add_module`,
`delete_module`.

**Frontend edits** — `write_formula`, `write_name`, `delete_name`,
`resize_table`, `clear_range`, `add_button`.

A change-set may carry both. When it does, the two layers are **one atomic
unit**: applied together, verified together, and a failure on either condemns
the whole thing.

```
.venv\Scripts\python.exe tools\propose.py "workbooks\YourFile.xlsm" changes\pending\my-change.json
```

`propose.py` writes nothing to the workbook. It shows the VBA diff and the
frontend diff, and records them in the change-set so there is something exact to
verify against later.

Then, once a human has actually approved it:

```
.venv\Scripts\python.exe tools\apply.py changes\pending\my-change.json --approved
```

Without `--approved` it refuses and writes nothing. With it, the order is fixed:
backup → VBA edits → frontend edits → save → re-export → re-inspect → compare
both diffs against the approved ones.

### When verification fails

The workbook **has** been written — the only way to know what a write produces
is to do it. So:

- the change-set stays in `changes/pending/`, stamped `MISMATCH`
- the backup path is printed and stamped
- the exports and metadata reflect reality

**Do not retry and do not fix forward.** Read the delta, decide whether the
extra change is acceptable, and either accept it (file it to `applied/` with a
reconciliation note, preserving the `MISMATCH` verdict) or reject it (restore
from the backup and rebuild the change-set from scratch).

An unreconciled mismatch blocks further change-sets against that workbook until
someone adjudicates it. That is deliberate: the workbook's state is no longer
known to match its export, so the next change-set's "before" is untrustworthy.

### The two tiers of frontend verification

- **Tier 1, blocking:** exactly the objects the change-set named — target cells'
  formulas and array state, names' RefersTo, tables' extents, named shapes'
  wiring. This decides the verdict.
- **Tier 2, informative:** a whole-workbook structure inspection, reported but
  never blocking. It catches side effects outside the named targets — but it
  also moves for innocent reasons (a write into an empty cell grows the
  `UsedRange`), which is exactly why it informs rather than decides.

Read tier 2 before committing. On a clean apply it is usually the target sheet's
`UsedRange` growing; anything else is worth a look.

## 4. Building a workbook from nothing

```python
from tools.builder import add_button, create_workbook
from tools.excel_session import session_scope

with session_scope():
    create_workbook("workbooks/Demo.xlsm")     # refuses to overwrite
```

Then build it up through change-sets like any other workbook: `add_module` for
the code, `write_formula` for the sheet, `add_button` to wire a control to a
macro.

`tests/test_builder.py` is the end-to-end smoke test for this path and needs no
fixture workbook — it creates one, wires a button, and reads it back through the
object inspector.

## 5. Running a macro

Macros are off by default and gated hard. A macro-enabled session needs **all
six** conditions from the macro policy at once — read it in CLAUDE.md before
using this.

```python
from tools.excel_session import MACRO, ExcelSession

with ExcelSession(approved_procedures=["SayHello"]) as session:
    wb = session.open_workbook(scratch_copy, mode=MACRO)   # temp dir, never workbooks/
    session.run_macro(wb, "SayHello")
```

The session refuses a path under `workbooks/`, refuses any procedure not on the
approved list, refuses network-touching procedures unless separately approved,
snapshots the file before the run, and logs what it did to `logs/macro-runs/`.

Capture the affected ranges before and after yourself — the tooling cannot know
which ranges mattered, and a run whose effects were not captured is a run that
cannot be reported.

## 6. Performance notes

A multi-step operation should run on one warm Excel instance:

```python
from tools.excel_session import borrowed_session, session_scope

with session_scope():
    ...                       # each step takes borrowed_session()
# one teardown here
```

Nested scopes reuse the outer instance. A borrowed step closes only the
workbooks it opened, so the next step can reopen the same file in a different
mode — Excel refuses to open one workbook twice in a single instance.

With no scope open, everything behaves exactly as it did before, so this is
opt-in per operation.

## 7. Troubleshooting

**"Cannot run the macro"** after adding a module — check the module for two
`Option Explicit` statements. A newly added VBA component is *not* empty; the
VBE pre-inserts a declaration section, and a duplicate option statement is a
compile error that makes the whole module uncallable.

**A workbook reads as locked** — the check is `~$` lock-file based. After an
Excel crash a stale one can linger. Delete it yourself; the tools will not.

**A teardown took ~12 seconds and reported a kill** — something held a
`Worksheet` or `Range` reference past the end of the session, which pins
`EXCEL.EXE` and makes it ignore `Quit()`. Keep those handles function-local or
set them to `None`. It can also happen with nothing held on a loaded machine.

**`export.py` dirties files on a no-op run** — that is a regression; the export
is supposed to be idempotent.

**An `AttributeError` about `inspect.signature`** — a script in `tools/` was
added without the `sys.path[0]` guard. `tools/inspect.py` shadows the stdlib
`inspect` module for anything run out of that directory.
