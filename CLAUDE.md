# Excel VBA AI Agent — Agent Rules

**If you are an agent reading this in a fresh clone, start here.**

**What this project is.** A local AI engineering environment for Excel
documents: inspect, build, edit, debug and test both **VBA** and the **workbook
frontend** under Git, with a propose → approve → apply → verify ceremony,
automatic backups, and macro testing on scratch copies. The workbook is treated
as an application, not a document: its VBA is source code, and its sheets,
formulas, names, tables, shapes, pivots, slicers and charts are equally part of
the program. Both halves are read, diffed and changed under the same ceremony.

**Where the rules live.** This file, and it is self-contained — every rule and
every hard-won constraint is here. `README.md` is for the human; this is the
operating contract for you. Read it before touching anything.

**A fresh clone is not a working environment.** It ships with no virtualenv, no
dependencies, and an empty `workbooks/`. If `.venv/` is missing, or
`tools/check_environment.py` has not passed, **environment setup comes first**
and nothing else works:

```
py -3.10 -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python tools\check_environment.py
```

That last command reports what is missing, including the one setting no tool may
change for the user: Trust Center → **Trust access to the VBA project object
model** (hard rule 6 — detect and instruct, never write that registry key).

**Then, before any workbook work**, read Rule #1 under Workflow rules. It is the
one that protects the user's data rather than the tool's correctness.

---

## Hard rules

1. **Read by default.** `ReadOnly=True` is the default for every workbook open,
   everywhere. Writing is possible only through the deliberate, gated path in
   [Write-safety rules](#write-safety-rules) — never incidentally, never as a
   side effect of a read task. If a task appears to need a write and no approved
   change-set exists, stop and ask.

2. **Back up first.** Every operation that touches a whole workbook copies it to
   `backups/<name>-YYYYMMDD-HHMMSS.<ext>` as its first step — even read-only
   ones. Never operate on the only copy of a workbook.

3. **All Excel access goes through `tools/excel_session.py`.** One session
   object, used as a context manager. Never call
   `win32com.client.Dispatch("Excel.Application")` ad hoc from another module,
   and never attach to the user's own running Excel (use `DispatchEx`). Excel is
   single-threaded — one session at a time.
   *(`tools/check_environment.py` is the one exception: it must probe COM before
   the session layer can be trusted, and follows the same cleanup contract.)*

   **A multi-step operation uses one warm session, not one per step.** Wrap the
   operation in `session_scope()` and have each step take `borrowed_session()`;
   a step then reuses the running instance and closes only the workbooks it
   opened, so the next step can reopen in a different mode. Nested
   `session_scope()` calls reuse the outer instance rather than starting a
   second Excel — "one session at a time" is enforced, not merely intended.
   With no scope open, `borrowed_session()` behaves exactly as a bare
   `ExcelSession()` does.

4. **Never run macros, except through the gated path.** Set
   `Application.AutomationSecurity = 3` (`msoAutomationSecurityForceDisable`)
   before any `Workbooks.Open`, so `Workbook_Open` cannot fire, and do not call
   `Application.Run`. That is the default for every session and every tool. The
   single exception is a **macro-enabled session**, which requires all six
   conditions in "Macro execution policy" below to hold at once. If even one
   does not hold, the answer is no.

5. **Never bypass the constraints list.** Read "Discovered constraints" before
   starting work. If a constraint blocks the task, report it — do not work
   around it.

6. **Never change Excel settings programmatically.** Trust Center / `AccessVBOM`
   is a manual user action. Detect and instruct; never write that registry key.

7. **Ask before anything destructive.** Deleting files, overwriting exports,
   killing processes the tools did not start, `git` history rewrites, removing
   VBA components — confirm with the user first.

8. **No orphaned processes.** Every Excel instance the tools start must be quit
   and released in a `finally` block, with its PID verified gone. An orphaned
   `EXCEL.EXE` is a bug, not an annoyance.

9. **Understand before you change.** A cell reference is not just a cell — check
   the sheet, whether it is a formula, which procedures read and write it,
   whether it is a named range or part of a table.

10. **Never commit cell values.** A workbook may hold real business data. The
    tracked `metadata/<name>-structure.json` is **always** redacted —
    `write_metadata()` runs it through `redact_values()` on every path, and
    there is no flag to turn that off. `--with-values` is purely additive: it
    writes a second full copy to `metadata/local/`, which is gitignored. Git
    history is hard to clean, so the safe path is the only path.

---

## Write-safety rules

These govern every workbook modification, **forever**. Where they are stricter
than anything above, they win.

1. **No silent writes.** Every workbook modification goes through the
   propose → approve → apply workflow. Never apply a change the user has not
   explicitly approved *in this conversation*. Approval of one change is not
   approval of the next.

2. **Backup before every write session.** A timestamped backup in `backups/` is
   created before the workbook is opened writable. **No backup, no write.**

3. **Writable opens are explicit and scoped.** `ReadOnly=True` stays the default
   everywhere; a write requires `mode="write"` passed deliberately, and the
   session logs it loudly. Open writable → apply → save → close. **Never hold a
   writable handle while waiting for user input**, and never use a warm session
   to keep one open across steps — the scope makes the *instance* long-lived,
   never the writable workbook.

4. **Save in the original format.** Map extension → FileFormat
   (`.xlsm`=52, `.xlsb`=50, `.xls`=56). Never let `SaveAs` guess. Saving a
   workbook in the wrong format is corruption.

5. **Verification is mandatory.** After every apply: re-export, diff, and
   confirm the diff equals the approved change exactly — nothing more, nothing
   less. A verification mismatch is a **stop-everything event**: report, do not
   retry, do not "fix forward".

6. **Macros stay dead.** `AutomationSecurity = ForceDisable` during write
   sessions too. Writing code never means running it.

7. **One workbook, one change-set at a time.** No batching edits across
   workbooks in one approval.

8. **Document modules are edited in place, never removed.** `ThisWorkbook` and
   worksheet modules: `CodeModule.DeleteLines` + `AddFromString` only. Removing
   them is impossible or destructive; never try. Standard and class modules may
   be replaced whole, but prefer in-place line surgery for small changes.

9. **`Attribute` lines are file artifacts, not code.** `CodeModule` never sees
   them. Strip file-level `Attribute` lines before writing code into a
   `CodeModule`, and ignore them when comparing. Procedure-level attributes
   (`VB_ProcData`) **cannot** be written via `CodeModule` — if a change would
   need one, stop and report.

10. **Respect encodings.** Exported VBA is not uniformly UTF-8; a module can
    come out cp1252. Read exported files with the encoding detected at export
    time; write to Excel as VBA strings and let COM handle it; never crash on
    non-UTF-8.

---

## Frontend-safety rules

The back and the front are one application, and the incidents worth learning
from are **cross-layer** ones. These govern every workbook-frontend
modification — cells, formulas, names, tables, shapes, pivots, slicers —
**forever**, on the same footing as the write-safety rules, and they win where
they are stricter.

F1. **Same ceremony, new layer.** Every frontend write goes through
    propose → approve → apply → verify. No direct cell pokes, ever —
    including "small" ones.

F2. **Frontend verification = re-inspect, not re-export.** After a frontend
    apply, the affected objects are re-inspected and the structure diff must
    equal the approved frontend diff exactly. VBA exports alone cannot verify
    a cell change.

    **Verification is two-tier, and only the first tier blocks:**

    - **Tier 1 — exact match on the edit's targets. Blocking.** Only the
      objects the change-set names: each target cell's formula, `.Formula2`,
      number format and array/spill state; each name's RefersTo and scope; each
      table's extent, header, column and row counts; each named shape's type,
      `OnAction`, anchor and caption. Produced diff must equal the approved diff
      exactly, or `MISMATCH` and full stop.
    - **Tier 2 — whole-workbook structure inspection. Informative, never
      blocking.** Reported in the apply output and summarised in the result
      stamp (`structure_check`, `structure_changed`); never changes the verdict
      or the exit code.

    **The trade-off.** Tier 1 is exact but narrow — blind to anything the
    change-set did not name (a spill reaching a neighbour, a resize shifting
    what sits below, a deleted name breaking a formula elsewhere). Tier 2 sees
    those but cannot decide anything, because it moves for reasons unrelated to
    the change — a write into an empty cell grows the `UsedRange`. Blocking on
    it would fail correct applies until someone widened the approval to cover
    noise, and a check that cries wolf stops being read. **Narrow decides, wide
    informs, a human judges.** Tier 2 is a detector, not a guarantee: what it
    reports has already landed, and the pre-change backup is still the way back.
    `--no-structure-check` skips it and is stamped `structure_check: skipped`
    rather than passing silently.

F3. **Values are data; structure is code.** The agent edits formulas, formats,
    names, table extents, and object properties. It does not write data values
    into cells unless the change-set explicitly marks a data-write and the user
    approves it as such. The metadata redaction regime (hard rule 10) applies to
    everything captured. There is deliberately **no `write_value` primitive**.

F4. **Cross-layer change-sets are atomic.** When a change needs VBA + frontend
    edits, one change-set carries both; propose shows both diffs; apply performs
    VBA first, then frontend, then verifies both layers; a mismatch on either
    layer is a full stop — no partial acceptance.

F5. **Formulas are written as formulas.** `write_formula` sets
    `.Formula`/`.Formula2` — never computed values pretending to be formulas.
    Array/spill formulas use `.Formula2`; the tool detects and preserves spill
    vs legacy CSE.

F6. **Calc-mode honesty.** Any frontend write that other code or formulas read
    afterwards must state its calc assumption. If a written formula's *result*
    is needed within the same operation, a targeted `.Calculate` is mandatory.

F7. **Pivot and table names are shared identifiers.** Renaming a table, pivot,
    or named range is always cross-layer: the change-set must include every VBA
    string and every formula that references the old name, found by **search,
    not memory**.

F8. **Protected sheets stop, not bypass.** If a target sheet is protected,
    report and stop. Unprotecting is the user's manual act, never the tool's.

**Inspection is not a write.** Reading shapes, pivots, slicers and charts is
read-only and always allowed — but *refreshing* a pivot or a slicer, or
recalculating to see a result, is a write and is governed by F1.

---

## Macro execution policy

Running a macro is the one thing that can change a workbook without going
through a change-set, so it is gated harder than writing is. The default is
"never" (hard rule 4). A **macro-enabled session** is permitted only when **all
six** of these hold at once — they are conjunctive, not a menu:

1. **Scratch copy only.** The macro runs against a copy in a temp directory,
   never a file in `workbooks/`. Not "a backup taken first" — a different file
   in a different directory. If the target path is under `workbooks/`, stop.

2. **Named procedures, approved this session.** The user names the exact
   procedures explicitly. Never a category, a wildcard, or a suite — "run the
   tests", "run the chain", "whatever it calls" are all refusals. Approval
   covers the named procedures in the conversation where it was given and does
   not carry to the next session, the next workbook, or a second run after the
   code changed. A named procedure calling others is still bounded by what the
   user named: if it calls something unapproved, that is a stop, not an implicit
   approval.

3. **Read and exported first.** The exact code about to run has been read and
   exported in its current state. Never execute code that has not been read —
   including code the user has just edited in the VBE but not re-exported. If
   the export is stale, re-export before running, not after.

4. **Every other open stays force-disabled.** `AutomationSecurity` is relaxed
   only inside the macro-enabled session, which is a **distinct, logged session
   type** — announced loudly on entry the way `mode="write"` is, recorded with
   what it ran, and never the default for any tool.

5. **No network-touching procedures.** Anything that reaches outside the
   workbook — HTTP calls, `MSXML2.XMLHTTP`, `ExportAsFixedFormat` to a network
   path, or mail — is excluded and needs its own separate, explicit approval
   naming that procedure and that reason. `NETWORK_PROCEDURES` in
   `tools/excel_session.py` carries the known-dangerous names.

6. **Every run reported.** Afterwards, state what ran, on which copy, and what
   changed — the last part being a read-only diff of the affected ranges and
   components against a snapshot taken before the run, not an assurance. A run
   whose effects were not captured is a run that cannot be reported, so take the
   snapshot first.

**Implemented.** `tools/excel_session.py` has a third mode, `MACRO`, and
enforces the policy in code:

- a session is macro-enabled only via `ExcelSession(approved_procedures=[...])`,
  and an **empty** list is refused rather than read as "approve nothing"
  (condition 2);
- `mode=MACRO` refuses any path under `workbooks/` outright —
  `_refuse_workbooks_dir` (condition 1) — and snapshots the scratch file before
  the run (condition 6);
- `AutomationSecurity` is relaxed only inside that session, which announces
  itself loudly and suppresses events so `Workbook_Open` still cannot fire
  (condition 4);
- `run_macro()` refuses a procedure not on the approved list, matching
  case-insensitively and on the bare name so `Module.Proc` cannot smuggle one
  in (condition 2), and refuses anything in `NETWORK_PROCEDURES` unless the
  session was built `network_approved=True` (condition 5);
- every run is recorded to `logs/macro-runs/<stamp>/run.json` (gitignored).

Conditions 3 (read and export the exact code first) and 6 (report what changed)
remain **yours to satisfy** — the tooling cannot know whether the export is
stale or whether you looked at the diff.

---

## VBA style rules

How VBA in this project should be written. These bind **every future
change-set**. Violations in existing code that are merely *encountered in
passing* are recorded as TODO flags in the proposal and left alone — never
fixed uninvited, because an unrequested cleanup widens the diff that
verification has to match (write-safety rule 5).

1. **Bulk array writes, not cell loops.** Read and write whole ranges as a
   single array (`.Value` on a block, `Range = Array`), never a `For` loop over
   cells. Per-cell COM is ~175× slower — 400 cells took 1.417s cell-by-cell
   against 0.008s as a block.

2. **Bracket application state, and restore it on every exit.** A procedure that
   changes `Calculation`, `EnableEvents`, `ScreenUpdating` or the rest restores
   them before *every* exit — the normal one, each early `Exit Sub`, and the
   error handler. A procedure with no error handler cannot honour this, so one
   that brackets state needs `On Error GoTo`.

3. **Never read a formula result mid-macro without forcing a recalc.** Under
   `xlCalculationManual` a formula cell holds its pre-write value, so a driver
   read after a write silently returns stale data. Either compute the value in
   VBA (`WorksheetFunction.CountA`, `End(xlUp).Row`) — preferred — or force a
   **targeted** recalc first: `ws.Calculate` when every precedent is on that
   sheet, `Application.Calculate` only when they are not.

4. **Named and table references over positional indices** in new code. A
   structured reference and a named range survive an inserted column;
   `Cells(i, 86)` does not.

5. **`Option Explicit` and sheet-qualified ranges** in any new or
   **structurally rewritten** procedure. Declare every variable with a type;
   qualify every `Range` and `Cells` with its sheet object, so the code does not
   depend on which sheet happens to be active.

   "Structurally rewritten" means the procedure's body is being reworked — its
   logic, its data flow, its shape. It does **not** mean a surgical patch that
   inserts or deletes a few lines in an otherwise untouched procedure, even
   though `replace_procedure` rewrites the whole block mechanically to land it.
   Judge by the intent of the change, not by the write primitive. A surgical
   patch flags the violations it passes over as TODO and leaves them; the next
   structural rewrite of that procedure clears them.

6. **Never name a local after a COM property or member.** `Value`, `Key`,
   `Name`, `Range`, `Cells`, `Count`, `Item`, `Row`, `Column`, `Text`,
   `Formula`, `Address`, `Parent`, `Offset`, `Resize` and their neighbours are
   all off limits as variable names. The VBE keeps **one casing table for the
   whole project**, so a local declared as `value` silently re-cases every
   `.Value` in every module — an unapproved diff across files the change never
   touched, and a verification failure at apply time. Name them so a collision
   is impossible: `totalValue`, `orderKey`, `sheetName`, `rowCount`.

   **The screen covers any identifier or keyword the new code introduces into a
   module, not just declarations.** Before adding a change-set, grep the export
   tree for every bare token the new code brings in — locals, procedure and
   constant names, and control-flow keywords like `GoTo` — and a nonzero count
   outside the procedure being edited, spelled differently, is the warning. But
   **a clean grep is not proof of safety, since it is the write that flips the
   casing table**, not the token's presence. The screen is a warning, not a
   clearance — the only reliable detection is a whole-project export diff. When
   a collision is unavoidable, say so in the proposal so the extra files are
   expected rather than a surprise. See the casing trap under "Discovered
   constraints".

---

## Workflow rules

### Rule #1: never work on the user's original file

**The workbook in `workbooks/` must be a COPY. The user's master stays outside
this project entirely.**

This outranks everything else here, because every other rule protects the
*correctness* of a change and this one protects the user's data if all of them
fail at once. Backups, verification and approval gates are real, but backups
live inside the project folder — a deleted folder, a bad restore, or a mistake
made outside the tools takes them with it. Only a master copy somewhere else is
a master copy.

**Enforced in tooling, not just written down.** A workbook with no
`vba/<name>/` export tree is one this project has never seen, so `export.py`
refuses its **first** export unless `--is-copy` is passed:

```
.venv\Scripts\python tools\export.py "workbooks\TheirCopy.xlsm" --is-copy
```

Never pass that flag on the user's behalf as a matter of course. It is their
confirmation, not a formality to clear — ask, get an answer, then pass it. If
they say the file in `workbooks/` *is* their only original, stop and have them
copy it out first. Once the export tree exists the flag is not needed again.

The same confirmation is part of rule 3 below: a new workbook prompts two
questions, not one — is it a copy, and is it maintained or one-off.

### 0. Session start: check for unreconciled mismatches

**Before any other work, every session**, list `changes/pending/` and read the
`result` block of each change-set there. A change-set in `pending/` carrying
`"verification": "MISMATCH"` is an **unreconciled mismatch**: the write landed
in the workbook, the produced diff did not equal the approved one, and nobody
has adjudicated it since. `apply.py` leaves it there deliberately — its
presence is the signal, and it does not expire.

Report every one found **first**, before touching anything else, naming for
each: the change-set id, its workbook, `applied_at`, and the backup path from
its stamp. Say plainly that it failed verification. Never let a mismatch be
discovered halfway through unrelated work, and never assume an old `applied_at`
means it was sorted out.

**An unreconciled mismatch blocks new change-sets on the same workbook.** Do
not propose, apply or approve another change against that workbook until it is
resolved — the workbook's committed state is not known to match its export, so
the next change-set's "before" is untrustworthy. Other workbooks are unaffected
(write-safety rule 7). Read-only work — inspection, export, answering
questions — is always fine.

Resolving one means the user adjudicates it, not the tools and not you. Present
the evidence — what the produced diff contained beyond the approved one, and
whether the extra delta is inert — and let them decide. Then:

- **Accepted.** File the change-set to `changes/applied/` and commit the delta.
  Preserve the `result` block exactly as `apply.py` wrote it, `MISMATCH` verdict
  included; record the cause, the checks, the adjudication and the commits under
  a separate top-level `reconciliation` key. The verdict is the record of what
  the write produced and is **never** revised.
- **Rejected.** Restore from the backup named in the stamp, and confirm the
  restore before anything else proceeds.

Never retry the write and never fix forward (write-safety rule 5), under either
outcome.

### 1. Namespaced exports

The `vba/` tree is namespaced per workbook:

```
vba/<WorkbookName>/modules/      *.bas
vba/<WorkbookName>/classes/      *.cls
vba/<WorkbookName>/forms/        *.frm  + *.frx + *.manifest.md
vba/<WorkbookName>/worksheets/   *.cls
vba/<WorkbookName>/workbook/     ThisWorkbook.cls
```

`<WorkbookName>` is the workbook filename without its extension. More than one
workbook can be tracked at once, and a flat tree would collide on common names
like `Module1` or `Sheet1`.

`metadata/` and `backups/` namespace by filename too.

### 2. Explicit scope

Every operation names the workbook it targets — in terminal output, in report
headers, in commit messages. Never "the workbook", never an implicit default. If
a command could act on more than one workbook, it names the one it chose and
why.

### 3. Ask on new workbooks

When a workbook appears in `workbooks/` with no `vba/<name>/` subtree yet, **ask
before the first export** — two questions, and the first one is Rule #1:

1. **Is this a COPY?** Confirm the user's master lives outside this project.
   Their answer is what `--is-copy` represents; do not pass it for them. If it
   is their only original, stop and have them copy it out first.
2. **Maintained or one-off?**
   - **maintained** — full Git tracking of its exported source
   - **one-off / scratch** — export locally, do not commit its `vba/` subtree;
     add `vba/<name>/` to `.gitignore` for the session

Never assume either answer, and never infer them from the filename. Record the
answers under "Tracked workbooks" so a later session does not re-ask.

### Tracked workbooks

| Workbook | Mode | Export tree |
|---|---|---|
| `HelloBuilder.xlsm` | **one-off / demo** — the built-from-nothing smoke test | not tracked (gitignored) |

### 4. Single-target verification

**Inspection, testing and verification target one workbook at a time.** Where a
workbook is the subject, name it explicitly rather than globbing `workbooks/`
and taking the first hit — otherwise the day a second workbook lands, the tests
silently change subject.

- **No dual-workbook passes.** Never run a tool over two workbooks "for
  comparison" unless that comparison is the task.
- **Scratch copies for tests come from a named source**, copied into a temp
  directory. The real file's hash is asserted unchanged afterwards.
- **This does not relax anything.** Explicit scope (rule 2) still applies.
- **A new workbook does not silently become a verification target** — rule 3
  applies first.

---

## Layout

```
changes/pending/   proposed change-sets, awaiting approval  (tracked)
changes/applied/   applied change-sets, with result stamps  (tracked)
workbooks/    the user drops a workbook here       (gitignored)
backups/      timestamped copies                   (gitignored)
captures/     range captures, hold real values     (gitignored)
logs/         macro run logs                       (gitignored)
vba/          exported VBA source, per workbook    (tracked)
metadata/     exported workbook structure as JSON  (tracked, redacted)
tools/        Python tool library
tests/        smoke tests
docs/guides/  usage guide
.venv/        project virtualenv                   (gitignored)
```

## Supported workbook formats

The tools accept **`.xlsm`, `.xlsb` and `.xls`** — all three can carry a VBA
project. The list lives in one place, `SUPPORTED_EXTENSIONS` in
`tools/excel_session.py`; every tool validates through `is_supported_workbook()`
rather than hardcoding an extension. Anything else (including `.xlsx`, which
cannot contain VBA) is rejected before COM is touched.

- `.xlsb` is a binary workbook — the frontend reads normally through COM, but it
  has no useful diff surface, so `metadata/` exports matter more for it.
- `.xls` is the legacy format: 65,536 rows / 256 columns, no ListObjects in
  older files (Excel Tables are 2007+). Do not assume
  `wb.Worksheets(...).ListObjects` exists — check first.

## Environment

- Python **3.10+** is required. Always use the project venv:
  `.venv\Scripts\python.exe`.
- Dependencies live in `requirements.txt` (`pywin32`).
- Run `python tools/check_environment.py` before starting work in a fresh clone.

## Tool inventory

| Tool | What it does |
|---|---|
| `excel_session.py` | the only way to talk to Excel; session scopes, modes, teardown |
| `backup.py` | timestamped copies |
| `check_environment.py` | preflight COM / Python / Trust Center probe |
| `vba_reader.py` | component enumeration, VBProject access |
| `export_vba.py` | export the VBA project to text, incrementally |
| `vba_writer.py` | VBA write primitives |
| `inspect_workbook.py` | sheets, cells, names, tables → structure report |
| `inspect_objects.py` | shapes + OnAction, pivots, slicers, charts |
| `frontend_ops.py` | frontend read/write primitives |
| `builder.py` | create a workbook; add a wired button |
| `changeset.py` | change-set schema, prediction, diffing |
| `range_capture.py` | read-only range capture and comparison |
| `propose.py` / `apply.py` | the ceremony: show, then apply and verify |
| `export.py` / `inspect.py` | CLI entry points |

Run the tests after any change to those layers:

```
.venv\Scripts\python.exe tests\test_entrypoints.py
.venv\Scripts\python.exe tests\test_session.py
.venv\Scripts\python.exe tests\test_builder.py
.venv\Scripts\python.exe tests\test_warm_session.py
```

`export.py` is idempotent: running it twice with no workbook change must leave
`git status` clean. If it does not, something has regressed.

Live test halves skip themselves when no workbook is present, so a fresh clone
with an empty `workbooks/` still runs the suite green.

---

## Discovered constraints

Every one of these silently produced a wrong result before it was understood.

### Session and process

- **`Application.Quit()` is asynchronous.** `EXCEL.EXE` survives for a moment
  after `Quit()` returns. Poll for the PID with a timeout (~10s) before
  declaring an orphan, or the cleanup check reports false failures.
- **Release `Worksheet` and `Range` references before the session exits.** A
  live COM reference to a *child* object pins `EXCEL.EXE`: `Quit()` is ignored,
  the session stalls for the full PID timeout and then force-kills. Measured:

  | Held reference at teardown | Teardown | Killed |
  |---|---|---|
  | none | 4.1 s | no |
  | `Worksheet` | 12.3 s | **yes** |
  | `Range` | 12.3 s | **yes** |
  | `VBComponent` | 4.1 s | no |
  | `Worksheet`, then set to `None` | 4.1 s | no |

  Application-level references do *not* pin it. Keep `ws`/`Range` handles
  function-local, or set them to `None` before leaving the `with` block.
  `_teardown` calls `gc.collect()` to sweep cycles and temporaries, but it
  cannot reach a reference still live in a caller's frame. **This matters most
  on the write path** — a forced kill right after a save is exactly the
  situation that risks a damaged file.
- **`Quit()` can stall even with nothing held.** On a loaded machine a session
  that opens a workbook and does nothing else stalled the full 10s and was
  force-killed on 4 of 5 consecutive runs. So the child-reference rule above is
  not the whole story; treat the timeout as a real possibility on every run.
- **Lock detection is `~$` file based**, which catches the common case (open in
  the user's own Excel) but not every one — a stale `~$` file after an Excel
  crash reads as locked. If a user reports a false lock, have them delete the
  `~$` file; the tools must never delete it themselves (rule 7).

### COM quirks: cells and structure

- **`Range.Address` is a property, not a method.** `cell.Address` returns
  `'$A$1'`; `cell.Address(False, False)` raises `TypeError` under pywin32 late
  binding. Strip the `$` yourself.
- **Per-cell COM access is ~175× slower than a bulk read.** 400 cells took
  1.417s cell-by-cell versus 0.008s as a block; 73,836 cells read in bulk in
  0.068s. Always fetch `.Value` / `.Formula` as a whole-range array.
- **`Range.NumberFormat` returns `None` when the range has mixed formats**, so
  it cannot be bulk-read. It has to be collected per cell — which is why
  `read_range` is capped by `max_cells`.
- **`SpecialCells` raises `com_error` on a protected sheet** and also when
  nothing matches — the two are indistinguishable from the exception alone.
  Check `ws.ProtectContents` to tell them apart.
- **Cell values are not all JSON-native.** pywin32 returns `decimal.Decimal` for
  currency-formatted cells and `pywintypes.datetime` for dates. Everything
  written to `metadata/` must go through `to_jsonable()`.
- **Very hidden sheets read normally** through COM — no need to unhide anything.
- **Excel's own names pollute `wb.Names`.** `_xlfn.*` function shims and
  `_FilterDatabase` entries appear alongside user names and mostly refer to
  `#NAME?`. They are flagged `builtin` rather than dropped.
- **Not every name is a range.** Names holding constants, formulas,
  `OFFSET(...)` ranges or slicer bindings fail `RefersToRange`; that is normal,
  not an error, and is reported as `resolves_to_range: false`.

### COM quirks: objects (shapes, pivots, slicers, charts)

- **`ws.Shapes` enumerates only the top level.** A button inside a group is
  invisible to it and lives in `shape.GroupItems`. On a real workbook a sheet
  reporting `Shapes.Count == 2` held **11 wired buttons**, all inside one group;
  the recursive total across that workbook was **262 shapes against 124
  top-level**, 113 carrying an `OnAction`. Any shape walk must recurse, and any
  count from `Shapes.Count` is a top-level count.
- **Shape names are not unique**, even on one sheet — two shapes with the same
  name can be wired to *different* macros. A shape is identified by container
  path + index, never by name alone.
- **`callable()` cannot distinguish a COM property from a method.** Every
  pywin32 `CDispatch` defines `__call__`, so `if callable(x): x()` invokes the
  *default member* of a perfectly good object and throws the object away. The
  only reliable test is whether the next member is reachable — `_member(obj,
  attr, probe)`.
- **The property-vs-method split is not consistent within one object.**
  `pt.RowFields` / `ColumnFields` / `PageFields` / `DataFields` are properties
  and raise `Member not found` when called; `pt.PivotFields()` and
  `ws.PivotTables()` are methods and return a bound method when *not* called.
  `SlicerCache.PivotTables` is a property. Resolve both spellings; never assume.
- **An unresolvable COM member returns a bound method instead of raising**, and
  `str()` of one is `"<bound method ... of <COMObject <unknown>>>"`. That string
  will happily land in metadata and be committed. Every text and boolean reader
  rejects callables for this reason.
- **`PivotField.CurrentPage` returns a `PivotItem`, not the documented
  `String`.** Read `.Name` through it.
- **A hidden `PivotField.Position` returns the error value `-2146826246`** as a
  *number* rather than raising, while `.Function` and `.CurrentPage` raise on
  fields that are not data / page fields. Numeric readers filter anything at or
  below `COM_ERROR_VALUE_FLOOR`.
- **Chart series bindings are real dependency edges.** A series bound to an
  `OFFSET`-driven workbook name follows a scroll bar's linked cell through the
  name, not through code — nothing in the VBA export shows it. Read
  `series[].formula` before touching those cells, names, or columns.
- **One slicer cache drives many pivots and can surface on several sheets**,
  with a different caption on each. The cache is the shared identifier; a slicer
  is only a view of it. F7 applies.
- **Slicer items are business data** — the distinct values of the source column.
  `redact_objects()` reduces them to `filtered` / `unfiltered`, along with pivot
  `refresh_date`, `cache_record_count`, page-field `current_page`, and chart
  titles. Redacting `refresh_date` also keeps the tracked file **idempotent**.
- **`TopLeftCell` on a grouped shape returns the *group's* anchor cell, not the
  child's own.** Every child of a group reports the group's box, identically. So
  `top_left_cell` locates a *top-level* shape and is useless for a grouped one;
  map its `Left`/`Top` in points onto a column instead.
- **`ZOrderPosition` is not contiguous across a group boundary.** A gap in the z
  sequence is normal and is **not** evidence of a hidden object; count the
  collections (`GroupItems`, `Buttons`, `OLEObjects`, `Pictures`) instead.
- **The whole object pass is cheap** — hundreds of shapes, dozens of pivots,
  slicer caches and charts read in well under a second, so enumerate rather than
  sample.

### VBA export quirks

- **`VBComponent.Export` works on document modules.** `ThisWorkbook` and
  worksheet modules export to proper `.cls` files with their `VERSION`/`BEGIN`/
  `END` header intact — better than hand-written `CodeModule` text, which is
  kept only as a fallback.
- **Procedure-level `Attribute` lines are invisible to `CodeModule`.** Lines
  like `Attribute Foo.VB_ProcData.VB_Invoke_Func = " \n14"` (a macro with a
  shortcut key) appear in the exported `.bas` but not in `CodeModule.Lines`. Any
  file-vs-VBE comparison must ignore **all** `Attribute` lines, or every module
  carrying one reads as a false mismatch.
- **Exported files are not uniformly UTF-8.** The VBE writes in the system ANSI
  codepage when the source needs it. Never assume UTF-8 when reading exported
  VBA back; try UTF-8, then cp1252.
- **`.frx` binaries are not reproducible.** Exporting an untouched form twice
  gives the same file length with a scattering of differing bytes (19 of 3096 on
  one form) — uninitialised padding and cached handles. `export_vba.py` keeps
  the existing `.frx` when the `.frm` and manifest are unchanged; without that,
  every export dirties the binaries.
- **MSForms controls are all generic `CDispatch`.** `type(ctl).__name__` is
  useless. Resolve the real type from the COM class id, falling back to the
  type-library interface name (`ICommandButton` → `CommandButton`).
- **Keep tool output ASCII.** The Windows console is cp1252; an em dash in a
  `print()` renders as a replacement character. Markdown files are UTF-8 and
  unaffected.

### VBA write quirks

- **`ProcOfLine` returns a tuple, not a string.** `ProcOfLine(Line, ProcKind)`
  declares ProcKind ByRef, so pywin32 hands back `('Name', 0)`. Passing that on
  to `ProcStartLine` raises a bare `Sub or Function not defined` that points
  nowhere near the real cause. `ProcStartLine`, `ProcCountLines` and
  `ProcBodyLine` are fine — only `ProcOfLine` has the out-param.
- **A procedure's span starts with the blank line above it.** Trimming leading
  blank lines before writing shortens the module by one line on every round
  trip. **Never trim blank lines** in code destined for a `CodeModule`.
- **`CodeModule.Lines()` has no trailing newline; exported files do.** Drop
  exactly one trailing newline when the text came from a file, and none when it
  came from `CodeModule`.
- **The VBE normalises trailing blank lines, in both directions.** A module with
  no trailing blank *gains* one on every rewrite; a module ending in a run of
  them *loses* one per rewrite until the run is gone, then stops. Measured on a
  module with four trailing blanks: 124→123→122→121→120, then stable, with the
  last code line untouched — bounded and non-destructive, but it means such a
  module cannot round-trip byte-identically until the run is consumed, and a
  change-set touching it produces an unapproved one-line diff (a `MISMATCH`,
  which is the safety net working). `_trim_vbe_trailing_blanks` compensates only
  for the gain direction.
- **A NEWLY ADDED MODULE IS NOT EMPTY.** `VBComponents.Add` returns a module
  that already contains whatever declaration section the VBE is configured to
  insert — with "Require Variable Declaration" on, it arrives holding
  `Option Explicit`. Append code that declares one too and the module ends up
  with **two `Option Explicit` statements, which is a compile error**: the
  module never compiles, every procedure in it becomes uncallable, and nothing
  says so. The export looks almost right, the procedure is listed, a button's
  `OnAction` resolves — and clicking it gives "Cannot run the macro".

  This bit for real on the first create-from-nothing build: the change-set
  verified `MISMATCH`, and the macro test then confirmed the procedure could not
  run at all. `add_module` now **reads the new module's actual contents after
  `Add`, discards them, and writes exactly the approved code**, reporting what
  it discarded as `vbe_pre_inserted`. **Every create-from-nothing path hits
  this**, and the VBE setting varies per machine — so a build that works on one
  machine can produce a different module on another unless the pre-inserted text
  is handled rather than assumed away. Never assume a freshly created VBA
  component is blank; read it.
- **A local named after a COM member re-cases the entire project.** The VBE
  keeps a single, project-wide casing table. One rewritten procedure declaring
  `Dim value As Double` rewrote every `.Value` in the project to `.value` —
  **184 occurrences across nine files**, none of which the change-set touched.
  VBA is case-insensitive so nothing broke, but a one-file approval produced a
  ten-file diff and stopped at verification, with the workbook already written.
  The same trap is set by `key`, `name`, `count`, `row`, `text` and every other
  member name.

  **It is not only declarations — any new identifier token will do.** Adding a
  single `On Error GoTo 0` re-cased `Application.Goto` to `Application.GoTo` in
  two modules the change-set never named: four lines, and the apply verified
  `MISMATCH`. Not a variable, not a rename, not even a change to the
  procedure's logic — a control-flow keyword the style rules *require*, whose
  spelling collided with a COM member name already in the project. The project
  already contained both spellings indefinitely, so what flips the table is a
  **write** that reintroduces the token, not its mere presence.

  **`predict_after` cannot foresee this.** It replaces the target procedure's
  text inside the exported file mechanically; a normalisation the VBE performs
  across other components at write time is invisible to it. An output-comparison
  test cannot see it either, since the re-casing is semantically inert. **Only
  apply-time verification catches this class**, which is exactly why the produced
  diff is compared against the approved one rather than trusted.

### Frontend write quirks

- **`Range.Formula` rewrites a dynamic-array formula and does not say so.**
  Writing `=SEQUENCE(3)` through `.Formula` stores `=@SEQUENCE(3)`: the
  implicit-intersection operator is inserted, `HasSpill` comes back False, and
  the cell returns **one** value instead of three. `.Formula` still reads back
  the text you wrote while `.Formula2` reads the `@` form — so **a round-trip
  check against `.Formula` alone passes while the formula is broken.** Write
  `.Formula2` and compare on `.Formula2`.
- **A spilled cell is not a formula cell.** Only the anchor holds the formula;
  the cells it spills into report `HasFormula=False` and `Formula=''`, and point
  home through `SpillParent`. Anything inventorying "cells with formulas" sees a
  three-cell spill as one formula and two blanks.
- **CSE and spill are different states that read the same as text.** A legacy
  Ctrl+Shift+Enter array reports `HasArray=True` + `CurrentArray`, `HasSpill`
  False, and returns the same un-`@`'d text from both `.Formula` and
  `.Formula2`. Only the flags can tell you which you have. Writing `.Formula2`
  over a CSE array silently converts it to a spill.
- **Writing a formula can change the cell's number format.** `=NOW()` written
  into a `General` cell comes back formatted as a date/time: Excel formats the
  cell to suit the result type. The new format is Excel's choice, not the edit's,
  and depends on the result type, the Excel version and the locale — so it is
  **not predictable from the formula text**. A change-set's frontend prediction
  marks the number format of a cell it writes as `<unpredicted>` on **both**
  sides of the comparison (`mask_unpredicted`), so the field produces no diff and
  no false match; an author who cares pins it with
  `expect: {number_format: ...}`. Nothing else was loosened.
- **`ListObject.TotalsRowRange` is `None`, not an error**, when `ShowTotals` is
  False — guard for None rather than catching.
- **`ListObject.TableStyle` returns `'\x00'`** under late binding. It is junk,
  not a style name; do not capture it.
- **Writing to a protected sheet raises a generic `com_error`** whose text is
  indistinguishable from a dozen other failures. F8 wants a refusal, not a
  caught error, so every writer checks `ProtectContents` **before** it writes.
- **`Names.Add` silently replaces an existing name of the same scope.** There is
  no "already exists" error to catch, so `write_name` reads first and reports
  `replaced_existing`.
- **A write session will not end with unsaved changes.** `ExcelSession.__exit__`
  raises `UnsavedChangesError` after closing without saving, so a scratch-copy
  test must call `save_workbook()` deliberately.

### Change-set workflow

- **A change-set carries the diff it was approved with**, and `apply.py`
  compares the diff the write actually produced against it. That comparison is
  the safety property — a stale change-set, an edit that touched more than
  intended, or an unexpected VBE normalisation all fail loudly instead of
  landing quietly. Never weaken the comparison to make an apply succeed.
- **`apply.py` writes before it verifies**, because the only way to know what a
  write produces is to do it. On a mismatch the workbook *has* changed — the
  pre-write backup is the way back, its path is printed and stamped, and the
  change-set stays in `pending/` marked `MISMATCH`. Never retry, never fix
  forward.
- **Tests must isolate `backups/`.** `apply.py` takes `--backups-dir`; without
  it a test run against a scratch copy writes backups into the project's real
  `backups/` that are indistinguishable by name from genuine ones.
- **`apply.py` never commits.** It prints the commit command so the user sees
  the verification result before anything enters history.
- **The frontend layer cannot be verified by re-exporting.** A cell change
  leaves the VBA export byte-identical, so a change-set that verified only the
  export would pass while writing anything at all to the frontend. Hence F2 and
  the second diff.
- **Both layers land inside one writable session, then one save.** An edit that
  raises does so *before* the save, so neither layer reaches disk — that is what
  makes F4's atomicity real rather than aspirational.
- **A mismatch on either layer condemns the whole change-set.** There is **no
  partial acceptance**: the layer that matched is still unverified work sitting
  in a saved workbook.
- **A frontend-only change-set still verifies the VBA layer**, and its diff must
  come back empty. Proving the back end did *not* move is part of verifying a
  front-end change.
- **Compare structure reports by identity, not by list index.** The wider net
  first compared positionally and reported a pivot as changed after a change
  that wrote one formula into one empty cell — two different pivots occupying
  the same index in the two reads. `normalise_structure()` sorts the
  order-insensitive sections by a stable identity key before comparing. Field
  order *inside* a pivot is meaningful and is left alone. After the fix, two
  consecutive reads of an unchanged workbook differ in **0** paths.

### Performance

- **Warm sessions.** `session_scope()` / `borrowed_session()` run a whole
  operation on one Excel instead of one per step. An apply used **four**
  instances (baseline export, baseline snapshot, the write, the verify) and now
  uses **one**; propose used two and now uses one. `apply.py --no-warm-session`
  restores the old behaviour so the two paths can be measured against each other
  on identical code. Measured, best of three: apply+verify **62.6s → 52.5s**,
  propose **16.7s → 13.6s**, full cycle **79.2s → 66.1s (-16.5%)**.
- **A borrowed step closes only what it opened.** Excel refuses to open the same
  workbook twice in one instance, so a read step followed by a write step must
  close in between — `close_opened_since()`, which also runs `gc.collect()`
  because a step's `Worksheet`/`Range` temporaries pin `EXCEL.EXE` and a warm
  session lives long enough for them to pile up.
- **The teardown is unchanged, only deferred.** References released, `gc`, then
  `Quit`, then the PID polled and killed if it will not go — same code, once per
  operation instead of once per step.
- **Incremental export.** `export_vba(..., incremental=True)` skips a component
  whose exported file already holds its current code, by line count + sha256
  over normalised code — never a timestamp or a cached manifest, so nothing can
  go stale, and every path that cannot make the comparison answers "changed".
  Skips ~23 of 25 components on a re-export. `--full-export` forces the
  unconditional path.
- **A MISMATCH is never decided by the gate.** When the incremental verification
  diff does not match, `apply.py` re-exports **in full** and lets that be the
  authority. If the two disagree, the change-set is stamped
  `export_gate: DISAGREED` and the tool says loudly that the gate is buggy.
- **The gate normalises exactly two artefacts**: the **single** trailing
  terminator on file text, and **procedure-level** attributes, which are
  invisible to `CodeModule`. File-level `Attribute VB_*` lines are stripped by
  the caller. Forms are never gated.
- **A speed gate must never narrow what a diff can see, and this one nearly
  did.** The first version trimmed *every* trailing blank line from both sides
  as "noise", which made it blind to the VBE's trailing-blank erosion: it called
  the module unchanged, skipped the export, and the difference never reached
  verification. It was caught because a test suite went from **6 failures to
  4** — an optimisation that makes a known-failing test pass is not an
  optimisation. **When a performance change alters what a check can detect, the
  change is wrong even when the missed difference is inert.**

### Python packaging trap

- **`tools/inspect.py` shadows the stdlib `inspect` module.** Running any script
  in `tools/` puts that directory first on `sys.path`, and stdlib modules import
  `inspect` internally (`dataclasses` does), so any entry point dies with
  `AttributeError: module 'inspect' has no attribute 'signature'`. Every
  runnable script in `tools/` repoints `sys.path[0]` at the project root
  **before importing anything else**. Any new entry point must copy that guard;
  `tests/test_entrypoints.py` checks that it is present and that each script
  still starts.
