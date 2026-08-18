"""Timestamped workbook backups.

Constraint 9: the first thing any full-workbook operation does is copy the file
to ``backups/``, even in a read-only workflow.
"""

from __future__ import annotations

import datetime as _dt
import logging
import os
import shutil
from pathlib import Path

log = logging.getLogger(__name__)

PROJECT_ROOT = Path(__file__).resolve().parents[1]
BACKUPS_DIR = PROJECT_ROOT / "backups"

TIMESTAMP_FORMAT = "%Y%m%d-%H%M%S"


def backup_workbook(
    path: str | os.PathLike[str],
    backups_dir: str | os.PathLike[str] | None = None,
) -> Path:
    """Copy a workbook to ``backups/<stem>-YYYYMMDD-HHMMSS<ext>``.

    The original extension is preserved — this project handles ``.xlsm``,
    ``.xlsb`` and ``.xls``, and renaming a workbook to the wrong extension
    makes it unopenable.

    Copies with :func:`shutil.copy2` so timestamps survive. Returns the backup
    path. Never overwrites: a collision within the same second gets a suffix.
    """
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(f"cannot back up, workbook not found: {source}")

    target_dir = Path(backups_dir) if backups_dir else BACKUPS_DIR
    target_dir.mkdir(parents=True, exist_ok=True)

    stamp = _dt.datetime.now().strftime(TIMESTAMP_FORMAT)
    target = target_dir / f"{source.stem}-{stamp}{source.suffix}"

    counter = 1
    while target.exists():
        target = target_dir / f"{source.stem}-{stamp}-{counter}{source.suffix}"
        counter += 1

    shutil.copy2(source, target)
    log.info("backed up %s -> %s", source.name, target.name)
    return target


def list_backups(
    stem: str | None = None, backups_dir: str | os.PathLike[str] | None = None
) -> list[Path]:
    """Existing backups, newest first, optionally filtered to one workbook."""
    target_dir = Path(backups_dir) if backups_dir else BACKUPS_DIR
    if not target_dir.is_dir():
        return []
    found = [
        p
        for p in target_dir.iterdir()
        if p.is_file() and p.suffix.lower() in (".xlsm", ".xlsb", ".xls")
        and (stem is None or p.name.startswith(f"{stem}-"))
    ]
    return sorted(found, key=lambda p: p.stat().st_mtime, reverse=True)
