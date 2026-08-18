"""The single, safe way to talk to Excel.

Every Excel COM access in this project goes through :class:`ExcelSession`.
Nothing else may Dispatch Excel directly (CLAUDE.md rule 3).

    from tools.excel_session import ExcelSession

    with ExcelSession() as session:
        wb = session.open_workbook("workbooks/MyFile.xlsm")
        print(wb.Name)
    # Excel is quit, COM released, and the PID verified gone -- even if the
    # body raised.

Constraints enforced here (docs/guides/excel-agent-phase1-guide.md):

* 2  -- ``AutomationSecurity = 3`` before any open, so macros never fire
* 3  -- one instance, ``DispatchEx``, cleanup guaranteed in ``finally``,
        PID tracked and killed if it will not go quietly
* 4  -- lock detection: an already-open workbook is reported, not fought
* 8  -- OneDrive paths are warned about

Phase 1/2 is read-only: :meth:`ExcelSession.open_workbook` always opens
``ReadOnly=True`` and :meth:`close_all` never saves.
"""

from __future__ import annotations

import gc
import logging
import os
import subprocess
import time
from contextlib import contextmanager
from pathlib import Path

log = logging.getLogger(__name__)

# msoAutomationSecurityForceDisable -- macros are disabled without prompting.
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3

# msoAutomationSecurityLow -- macros run without prompting. Set ONLY inside a
# macro-enabled session (CLAUDE.md "Macro execution policy"), never otherwise.
MSO_AUTOMATION_SECURITY_LOW = 1

PROJECT_ROOT = Path(__file__).resolve().parents[1]
WORKBOOKS_DIR = PROJECT_ROOT / "workbooks"

# Where a macro-enabled session records what it did. Gitignored: the run log
# names real workbooks and the snapshot is a full copy of user data (rule 10).
MACRO_RUN_LOG_DIR = PROJECT_ROOT / "logs" / "macro-runs"

# Policy condition 5: procedures that reach outside the workbook are excluded
# unless separately approved. Compared case-insensitively against the bare
# procedure name.
NETWORK_PROCEDURES = ("get_stock_data",)

# Workbook formats the tools accept. .xlsm/.xlsb are macro-capable; .xls is the
# legacy binary format and may also carry VBA. Anything else is rejected early
# rather than failing deep inside COM.
SUPPORTED_EXTENSIONS = (".xlsm", ".xlsb", ".xls")

# Write-safety rule 4: extension -> XlFileFormat. Saving a workbook in the wrong
# format is corruption, so the format is asserted rather than guessed.
#   52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
#   50 = xlExcel12                     (.xlsb)
#   56 = xlExcel8                      (.xls)
FILE_FORMATS = {".xlsm": 52, ".xlsb": 50, ".xls": 56}

READ = "read"
WRITE = "write"
MACRO = "macro"

# Excel Quit() is asynchronous: the process outlives the call by a moment.
# Poll for this long before treating it as an orphan (Phase 1 finding).
PID_EXIT_TIMEOUT = 10.0

# After a kill, give the OS this long to reap the process.
PID_KILL_TIMEOUT = 5.0


class ExcelSessionError(RuntimeError):
    """Base class for session failures."""


class WorkbookNotFoundError(ExcelSessionError):
    """The requested workbook path does not exist."""


class UnsupportedWorkbookError(ExcelSessionError):
    """The path is not one of SUPPORTED_EXTENSIONS."""


class WorkbookLockedError(ExcelSessionError):
    """The workbook is already open elsewhere (constraint 4)."""


class WriteNotPermittedError(ExcelSessionError):
    """A writable open was attempted without satisfying the write-safety rules."""


class UnsavedChangesError(ExcelSessionError):
    """A write session ended with unsaved changes. They were discarded."""


class MacroNotPermittedError(ExcelSessionError):
    """A macro-enabled session or a macro run was refused by the policy."""


class FileFormatMismatchError(ExcelSessionError):
    """The workbook's format does not match its extension; refusing to save."""


def is_supported_workbook(path: str | os.PathLike[str]) -> bool:
    """True if the path has an extension this project can open."""
    return Path(path).suffix.lower() in SUPPORTED_EXTENSIONS


def expected_file_format(path: str | os.PathLike[str]) -> int:
    """The XlFileFormat a workbook with this extension must be saved as."""
    suffix = Path(path).suffix.lower()
    try:
        return FILE_FORMATS[suffix]
    except KeyError:
        raise UnsupportedWorkbookError(
            f"no known file format for {suffix!r}; "
            f"expected one of {', '.join(SUPPORTED_EXTENSIONS)}"
        ) from None


def _refuse_workbooks_dir(resolved: Path) -> None:
    """Policy condition 1: macros never run against a file in ``workbooks/``.

    A backup does not license running against the real file -- the target has
    to be a different file in a different directory.
    """
    inside_project = False
    try:
        inside_project = resolved.is_relative_to(WORKBOOKS_DIR)
    except AttributeError:  # pragma: no cover -- Python < 3.9
        inside_project = str(resolved).startswith(str(WORKBOOKS_DIR))
    if inside_project or any(part.lower() == "workbooks" for part in resolved.parent.parts):
        raise MacroNotPermittedError(
            f"refusing to run macros against {resolved} -- it sits under a "
            "workbooks/ directory. A macro-enabled session runs only on a scratch "
            "copy in a temp directory (policy condition 1). Copy it out first."
        )


def _lock_file_for(path: Path) -> Path:
    """Excel's owner file: ``Book.xlsm`` -> ``~$Book.xlsm``."""
    return path.with_name("~$" + path.name)


def _pid_alive(pid: int) -> bool:
    """True if an EXCEL.EXE with this PID is still in the task list."""
    try:
        out = subprocess.run(
            ["tasklist", "/FI", f"PID eq {pid}", "/NH"],
            capture_output=True,
            text=True,
            timeout=15,
        ).stdout
    except Exception:  # tasklist unavailable -- cannot prove it is alive
        return False
    return "EXCEL.EXE" in out.upper()


def _wait_for_pid_exit(pid: int, timeout: float = PID_EXIT_TIMEOUT) -> bool:
    """Poll until the PID is gone. True if it exited within ``timeout``.

    Excel ``Quit()`` returns before the process has torn down, so an immediate
    check reports a false orphan. Anything still alive after the timeout is a
    genuine leak (Phase 1 finding, shared with tools/check_environment.py).
    """
    deadline = time.monotonic() + timeout
    while True:
        if not _pid_alive(pid):
            return True
        if time.monotonic() >= deadline:
            return False
        time.sleep(0.25)


def _kill_pid(pid: int) -> bool:
    """Force-kill a PID the session started. True if it is gone afterwards."""
    try:
        subprocess.run(
            ["taskkill", "/F", "/PID", str(pid)],
            capture_output=True,
            text=True,
            timeout=15,
        )
    except Exception as exc:
        log.error("taskkill on PID %s failed: %s", pid, exc)
    return _wait_for_pid_exit(pid, PID_KILL_TIMEOUT)


# --------------------------------------------------------- warm sessions
#
# Booting Excel is the dominant cost of every multi-step operation: a single
# apply used to start and quit Excel four times (baseline export, baseline
# snapshot, the write, the verify). A *session scope* keeps one instance alive
# for the whole operation and hands it to each step.
#
# Nothing about the guarantees changes -- the teardown is the same teardown
# (references released, gc, Quit, PID reaped, killed if it will not go), it just
# happens once at the end of the operation instead of once per step. Every
# refusal rule is untouched: reads are still read-only, writes still need
# mode="write" and a backup, macros are still force-disabled.

_ambient: list["ExcelSession"] = []


def active_session() -> "ExcelSession | None":
    """The warm session serving the current operation, if there is one."""
    return _ambient[-1] if _ambient else None


@contextmanager
def session_scope(**kwargs):
    """Run a whole multi-step operation on one Excel instance.

        with session_scope() as session:
            baseline = export_snapshot(path)     # borrows this instance
            ...                                  # so does everything else
        # one teardown, here

    Nested scopes reuse the outer instance rather than starting a second one --
    Excel is single-threaded and one session at a time is the rule (hard rule
    3), so nesting must not mean two processes.
    """
    existing = active_session()
    if existing is not None:
        yield existing
        return

    session = ExcelSession(**kwargs)
    with session:
        _ambient.append(session)
        try:
            yield session
        finally:
            _ambient.pop()


@contextmanager
def borrowed_session(**kwargs):
    """The session for one *step*: the warm one if a scope is open, else its own.

    A borrowed step closes the workbooks it opened on the way out, so the next
    step starts clean and can open the same workbook in a different mode --
    Excel refuses to open a workbook twice in one instance. The instance itself
    is left running for the scope to tear down.

    With no scope open this is exactly the old behaviour: a private session,
    fully torn down when the step ends.
    """
    warm = active_session()
    if warm is None:
        with ExcelSession(**kwargs) as own:
            yield own
        return

    before = list(warm._opened)
    try:
        yield warm
    finally:
        # Close only what this step opened; never touch the caller's handles.
        warm.close_opened_since(before)


class ExcelSession:
    """A single Excel instance, guaranteed to be cleaned up.

    Use as a context manager. The Excel process is private to this session
    (``DispatchEx``), so quitting it can never close a workbook the user has
    open in their own Excel.

    For a multi-step operation, prefer :func:`session_scope` — one instance for
    the whole operation, with the same teardown guarantees at the end.
    """

    def __init__(
        self,
        *,
        kill_on_leak: bool = True,
        approved_procedures: list[str] | None = None,
        network_approved: bool = False,
        run_log_dir: str | os.PathLike[str] | None = None,
    ) -> None:
        self.app = None
        self.pid: int | None = None
        self._opened: list = []
        self._kill_on_leak = kill_on_leak
        self._com_initialised = False
        self.warnings: list[str] = []
        # Write-session bookkeeping (write-safety rules 2 and 3).
        self.backups: dict[Path, Path] = {}
        self._writable: dict[int, Path] = {}
        self._saved: set[int] = set()
        # Macro execution policy. A session is macro-enabled only when an
        # explicit, non-empty approved-procedure list is supplied.
        self.macro_enabled = approved_procedures is not None
        self.approved_procedures: tuple[str, ...] = tuple(approved_procedures or ())
        self.network_approved = bool(network_approved)
        self._run_log_dir = Path(run_log_dir) if run_log_dir else MACRO_RUN_LOG_DIR
        self._macro_runs: list[dict] = []
        self._macro_snapshots: dict[Path, Path] = {}
        self._session_stamp = time.strftime("%Y%m%d-%H%M%S")
        if self.macro_enabled and not self.approved_procedures:
            raise MacroNotPermittedError(
                "a macro-enabled session needs an explicit, non-empty list of "
                "approved procedure names (policy condition 2). An empty list is "
                "not 'approve nothing' -- it is a mistake, so this is refused "
                "rather than treated as a read-only session."
            )

    # -- lifecycle -----------------------------------------------------------

    def __enter__(self) -> "ExcelSession":
        import pythoncom
        import win32com.client
        import win32process

        pythoncom.CoInitialize()
        self._com_initialised = True
        try:
            # DispatchEx: a private instance, never the user's own Excel.
            self.app = win32com.client.DispatchEx("Excel.Application")
            self.app.Visible = False
            self.app.DisplayAlerts = False
            # Constraint 2: set before any Open so Workbook_Open cannot fire.
            self.app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
            if self.macro_enabled:
                # A distinct, loudly announced session type (condition 4).
                self.app.AutomationSecurity = MSO_AUTOMATION_SECURITY_LOW
                # Workbook_Open must still not fire: ThisWorkbook.Workbook_Open
                # sets Application.DisplayFormulaBar = False, which persists.
                # Only the explicitly named procedures may run.
                self.app.EnableEvents = False
                log.warning(
                    "MACRO-ENABLED SESSION %s: approved = [%s]; events suppressed; "
                    "network procedures %s",
                    self._session_stamp,
                    ", ".join(self.approved_procedures),
                    "APPROVED" if self.network_approved else "excluded",
                )
            try:
                _, self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)
            except Exception as exc:
                log.warning("could not resolve Excel PID: %s", exc)
            log.debug("Excel %s started, PID %s", self.app.Version, self.pid)
        except Exception:
            # Never leave a half-built session (or its process) behind.
            self._teardown()
            raise
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:
        # Rule 3: a write session must not end with unsaved changes. They are
        # discarded (never silently saved) and reported.
        abandoned = self._unsaved_writable()
        self._teardown()

        if self.macro_enabled:
            # After teardown: the file is released, so before/after can be hashed.
            try:
                self._write_run_log()
            except Exception as exc:  # a failed log must not mask a real error
                log.error("could not write macro run log: %s", exc)

        if abandoned:
            names = ", ".join(sorted(abandoned))
            message = (
                f"write session ended with unsaved changes to {names}; "
                "the workbook was closed WITHOUT saving. Call save_workbook() "
                "before leaving the session, or discard deliberately."
            )
            self.warnings.append(message)
            log.error(message)
            if exc_type is None:
                # Nothing else is propagating, so this must not pass silently.
                raise UnsavedChangesError(message)

        return False  # never swallow the caller's exception

    def _unsaved_writable(self) -> list[str]:
        """Names of writable workbooks still holding unsaved edits."""
        pending: list[str] = []
        for wb in self._opened:
            if id(wb) not in self._writable:
                continue
            try:
                if not bool(wb.Saved):
                    pending.append(str(wb.Name))
            except Exception:
                continue
        return pending

    def _teardown(self) -> None:
        """Close, quit, release, verify. Must not raise."""
        pid = self.pid
        try:
            self.close_all()
        except Exception as exc:
            log.error("close_all during teardown failed: %s", exc)

        # Child-object references (Worksheet, Range) pin EXCEL.EXE and make it
        # ignore Quit(). Collect anything unreachable before quitting so cycles
        # and stale temporaries do not cost a 10s stall and a forced kill.
        # A reference still live in a caller's frame cannot be helped from here
        # -- see the release rule in CLAUDE.md.
        self._opened.clear()
        self._writable.clear()
        gc.collect()

        try:
            if self.app is not None:
                self.app.Quit()
        except Exception as exc:
            log.error("Excel Quit() failed: %s", exc)
        finally:
            # Drop the COM reference so Excel can actually exit.
            self.app = None
            gc.collect()

        if self._com_initialised:
            try:
                import pythoncom

                pythoncom.CoUninitialize()
            except Exception as exc:
                log.error("CoUninitialize failed: %s", exc)
            self._com_initialised = False

        if pid is not None and not _wait_for_pid_exit(pid):
            msg = f"EXCEL.EXE PID {pid} survived Quit() after {PID_EXIT_TIMEOUT:.0f}s"
            if self._kill_on_leak:
                killed = _kill_pid(pid)
                msg += " -- killed" if killed else " -- KILL FAILED, orphan remains"
                log.warning(msg)
            else:
                log.error(msg)
            self.warnings.append(msg)

    # -- workbooks -----------------------------------------------------------

    def open_workbook(
        self,
        path: str | os.PathLike[str],
        mode: str = READ,
        *,
        backups_dir: str | os.PathLike[str] | None = None,
    ):
        """Open a workbook and return the COM handle.

        ``mode="read"`` (the default everywhere) opens ``ReadOnly=True``.

        ``mode="write"`` must be passed deliberately (write-safety rule 3) and:

        * refuses if the workbook is locked by another Excel,
        * takes a timestamped backup **first** and records it — no backup, no
          write (rule 2),
        * opens ``ReadOnly=False``,
        * logs the writable open prominently.

        Macros stay force-disabled in write mode too (rule 6) — that is set once
        on the Application in ``__enter__`` and never relaxed.

        Raises :class:`UnsupportedWorkbookError`, :class:`WorkbookNotFoundError`,
        :class:`WorkbookLockedError` or :class:`WriteNotPermittedError` before
        touching COM.
        """
        if self.app is None:
            raise ExcelSessionError("session is not active -- use it as a context manager")

        if mode not in (READ, WRITE, MACRO):
            raise WriteNotPermittedError(
                f"unknown open mode {mode!r}; expected {READ!r}, {WRITE!r} or {MACRO!r}"
            )

        if mode == MACRO and not self.macro_enabled:
            raise MacroNotPermittedError(
                f"mode={MACRO!r} needs a macro-enabled session. Construct "
                "ExcelSession(approved_procedures=[...]) naming the procedures the "
                "user approved in this conversation (policy condition 2)."
            )

        resolved = Path(path).expanduser().resolve()

        if not is_supported_workbook(resolved):
            raise UnsupportedWorkbookError(
                f"{resolved.name}: unsupported extension {resolved.suffix!r}; "
                f"expected one of {', '.join(SUPPORTED_EXTENSIONS)}"
            )
        if not resolved.is_file():
            raise WorkbookNotFoundError(f"workbook not found: {resolved}")

        # Constraint 4: detect the lock, do not fight it.
        lock = _lock_file_for(resolved)
        if lock.exists():
            raise WorkbookLockedError(
                f"{resolved.name} appears to be open already (lock file {lock.name}). "
                "Close it in Excel and retry -- this tool will not force the lock."
            )

        # Constraint 8: OneDrive sync causes save/lock havoc.
        if "onedrive" in str(resolved).lower():
            warning = (
                f"{resolved.name} is on a OneDrive-synced path; "
                "work from a local copy to avoid sync/lock problems"
            )
            log.warning(warning)
            self.warnings.append(warning)

        if mode == MACRO:
            # Condition 1: scratch copy only, never a file under workbooks/.
            _refuse_workbooks_dir(resolved)
            expected_file_format(resolved)  # fail early on an unknown format
            # Condition 6: 'what changed' needs a before, so snapshot first.
            snapshot = self._macro_snapshot(resolved)
            log.warning(
                "OPENING MACRO-ENABLED: %s (scratch copy; pre-run snapshot %s)",
                resolved.name, snapshot.name,
            )
            wb = self.app.Workbooks.Open(
                str(resolved),
                UpdateLinks=0,
                ReadOnly=False,
                AddToMru=False,
                Notify=False,
                CorruptLoad=0,
            )
            self._writable[id(wb)] = resolved
        elif mode == WRITE:
            # Rule 2: no backup, no write. Taken before the file is opened.
            expected_file_format(resolved)  # fail early on an unknown format
            backup_path = self._ensure_backup(resolved, backups_dir)
            log.warning(
                "OPENING WRITABLE: %s (backup: %s)", resolved.name, backup_path.name
            )
            wb = self.app.Workbooks.Open(
                str(resolved),
                UpdateLinks=0,
                ReadOnly=False,
                AddToMru=False,
                Notify=False,
                CorruptLoad=0,
            )
            self._writable[id(wb)] = resolved
        else:
            log.debug("opening %s read-only", resolved)
            wb = self.app.Workbooks.Open(
                str(resolved),
                UpdateLinks=0,       # never refresh external links
                ReadOnly=True,       # read mode is the default everywhere
                AddToMru=False,      # do not pollute the user's recent files
                Editable=False,
                Notify=False,        # fail rather than queue on a locked file
                CorruptLoad=0,       # xlNormalLoad
            )

        self._opened.append(wb)
        return wb

    def _ensure_backup(
        self, resolved: Path, backups_dir: str | os.PathLike[str] | None
    ) -> Path:
        """Back up a workbook once per session, before it is opened writable."""
        existing = self.backups.get(resolved)
        if existing is not None and existing.is_file():
            log.debug("reusing this session's backup of %s", resolved.name)
            return existing

        from tools.backup import backup_workbook

        try:
            backup_path = backup_workbook(resolved, backups_dir)
        except Exception as exc:
            raise WriteNotPermittedError(
                f"refusing to open {resolved.name} writable: backup failed ({exc}). "
                "No backup, no write."
            ) from exc

        self.backups[resolved] = backup_path
        return backup_path

    def _macro_snapshot(self, resolved: Path) -> Path:
        """Copy the scratch workbook before any macro is allowed to touch it."""
        existing = self._macro_snapshots.get(resolved)
        if existing is not None and existing.is_file():
            return existing

        import shutil

        run_dir = self._run_log_dir / self._session_stamp
        run_dir.mkdir(parents=True, exist_ok=True)
        target = run_dir / f"pre-run-{resolved.name}"
        shutil.copy2(resolved, target)
        self._macro_snapshots[resolved] = target
        return target

    def run_macro(self, wb, procedure: str) -> dict:
        """Run one approved procedure in a macro-enabled session.

        Refuses anything not named in ``approved_procedures`` (condition 2), and
        anything in :data:`NETWORK_PROCEDURES` unless the session was built with
        ``network_approved=True`` (condition 5). Names are matched
        case-insensitively, as VBA itself is, and a ``Module.Proc`` form is
        compared on the bare procedure name.

        Every call is recorded and ends up in the session's run log.
        """
        if not self.macro_enabled:
            raise MacroNotPermittedError(
                "run_macro() needs a macro-enabled session (policy condition 2)."
            )

        name = str(procedure).strip()
        bare = name.rsplit(".", 1)[-1].lower()
        approved = {a.rsplit(".", 1)[-1].lower() for a in self.approved_procedures}
        if bare not in approved:
            raise MacroNotPermittedError(
                f"{procedure!r} is not in this session's approved list "
                f"[{', '.join(self.approved_procedures)}]. Approval is per "
                "procedure and per session -- a procedure reached indirectly is "
                "still unapproved (policy condition 2)."
            )
        if bare in NETWORK_PROCEDURES and not self.network_approved:
            raise MacroNotPermittedError(
                f"{procedure!r} reaches outside the workbook and is excluded from "
                "a macro-enabled session unless separately approved "
                "(policy condition 5)."
            )

        target = f"'{wb.Name}'!{name}"
        entry = {
            "procedure": name,
            "workbook": str(wb.Name),
            "target": target,
            "started_at": time.strftime("%Y-%m-%dT%H:%M:%S"),
            "ok": False,
            "error": None,
        }
        log.warning("RUNNING MACRO: %s on %s", name, wb.Name)
        t0 = time.time()
        try:
            self.app.Run(target)
            entry["ok"] = True
        except Exception as exc:
            entry["error"] = f"{type(exc).__name__}: {exc}"
            raise
        finally:
            entry["finished_at"] = time.strftime("%Y-%m-%dT%H:%M:%S")
            entry["seconds"] = round(time.time() - t0, 3)
            self._macro_runs.append(entry)
            log.warning(
                "MACRO %s: %s in %.2fs",
                name, "ok" if entry["ok"] else "FAILED", entry["seconds"],
            )
        return entry

    def _write_run_log(self) -> Path | None:
        """Record what this macro-enabled session ran and what it changed.

        Policy condition 6. Written to a gitignored directory: it names real
        workbooks and sits beside a full copy of user data (hard rule 10).
        """
        import hashlib
        import json

        if not self._macro_runs and not self._macro_snapshots:
            return None

        run_dir = self._run_log_dir / self._session_stamp
        run_dir.mkdir(parents=True, exist_ok=True)

        def digest(path: Path) -> str:
            return hashlib.sha256(Path(path).read_bytes()).hexdigest()

        workbooks = []
        for source, snapshot in self._macro_snapshots.items():
            try:
                before, after = digest(snapshot), digest(source)
            except OSError as exc:
                workbooks.append({"workbook": str(source), "error": str(exc)})
                continue
            workbooks.append({
                "workbook": str(source),
                "pre_run_snapshot": str(snapshot),
                "sha256_before": before,
                "sha256_after": after,
                "changed": before != after,
                "bytes_before": Path(snapshot).stat().st_size,
                "bytes_after": Path(source).stat().st_size,
            })

        payload = {
            "session": self._session_stamp,
            "approved_procedures": list(self.approved_procedures),
            "network_approved": self.network_approved,
            "runs": self._macro_runs,
            "workbooks": workbooks,
            "warnings": list(self.warnings),
        }
        path = run_dir / "run.json"
        path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        log.warning(
            "macro run log: %s (%d run(s), %d workbook(s))",
            path, len(self._macro_runs), len(workbooks),
        )
        return path

    def save_workbook(self, wb) -> None:
        """Save a workbook that was opened writable, in its original format.

        Write-safety rule 4. ``Workbook.Save()`` is used rather than ``SaveAs``
        because it preserves the existing format outright — there is nothing for
        Excel to guess. The format is still asserted against the extension
        first, so a mismatch is reported instead of written.
        """
        source = self._writable.get(id(wb))
        if source is None:
            raise WriteNotPermittedError(
                f"{wb.Name!r} was not opened with mode='write'; refusing to save"
            )

        expected = expected_file_format(source)
        try:
            actual = int(wb.FileFormat)
        except Exception as exc:
            raise FileFormatMismatchError(
                f"could not read FileFormat of {wb.Name!r}: {exc}"
            ) from exc

        if actual != expected:
            raise FileFormatMismatchError(
                f"{wb.Name!r} reports FileFormat {actual} but its extension "
                f"{source.suffix!r} implies {expected}. Refusing to save -- "
                "saving in the wrong format corrupts the workbook."
            )

        log.warning("SAVING: %s (format %s, preserved)", source.name, actual)
        wb.Save()
        self._saved.add(id(wb))

    def has_unsaved_changes(self, wb) -> bool:
        """True if a writable workbook has pending edits."""
        try:
            return not bool(wb.Saved)
        except Exception:
            return False

    def close_all(self) -> None:
        """Close every workbook this session opened, without saving."""
        while self._opened:
            wb = self._opened.pop()
            self._close_one(wb)

    def close_opened_since(self, kept: list) -> None:
        """Close workbooks opened after ``kept`` was captured, keep the rest.

        This is what makes a warm session reusable across steps: each step
        leaves the instance running but hands back a clean slate, because Excel
        refuses to open the same workbook twice in one instance -- and a read
        step followed by a write step does exactly that.
        """
        keep_ids = {id(wb) for wb in kept}
        remaining = []
        for wb in self._opened:
            if id(wb) in keep_ids:
                remaining.append(wb)
            else:
                self._close_one(wb)
                self._writable.pop(id(wb), None)
                self._saved.discard(id(wb))
        self._opened = remaining
        # A step's Worksheet/Range temporaries pin EXCEL.EXE just as they do at
        # teardown, and a warm session lives long enough for them to accumulate.
        gc.collect()

    def _close_one(self, wb) -> None:
        try:
            wb.Close(SaveChanges=False)
        except Exception as exc:
            log.error("closing workbook failed: %s", exc)

    # -- introspection -------------------------------------------------------

    @property
    def version(self) -> str:
        if self.app is None:
            raise ExcelSessionError("session is not active")
        return str(self.app.Version)
