# -*- coding: utf-8 -*-
"""Small automatic backups for local DOC RRT Assistente state."""
from __future__ import annotations

import os
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Iterable, Optional


CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
BACKUP_DIR = CONFIG_DIR / "backups"
MAX_BACKUPS = 30


def _safe_reason(reason: str) -> str:
    safe = re.sub(r"[^A-Za-z0-9._-]+", "_", str(reason or "backup")).strip("._-")
    return safe[:60] or "backup"


def _copy_file(source: Path, target_dir: Path) -> None:
    if not source.is_file():
        return
    target_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, target_dir / source.name)


def _copy_tree_files(source_dir: Path, target_dir: Path, patterns: Iterable[str]) -> None:
    if not source_dir.is_dir():
        return
    for pattern in patterns:
        for source in source_dir.glob(pattern):
            if source.is_file():
                destination = target_dir / source.name
                target_dir.mkdir(parents=True, exist_ok=True)
                shutil.copy2(source, destination)


def prune_backups(max_backups: int = MAX_BACKUPS) -> None:
    if not BACKUP_DIR.is_dir():
        return
    backups = sorted(
        [path for path in BACKUP_DIR.iterdir() if path.is_dir()],
        key=lambda path: path.stat().st_mtime,
        reverse=True,
    )
    for old in backups[int(max_backups) :]:
        shutil.rmtree(old, ignore_errors=True)


def create_state_backup(
    reason: str,
    *,
    input_dir: Optional[Path] = None,
    converted_dir: Optional[Path] = None,
    extra_files: Iterable[Path] = (),
) -> Path:
    """Create a local backup of app state and current internal working files."""
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BACKUP_DIR / f"{stamp}_{_safe_reason(reason)}"
    backup.mkdir(parents=True, exist_ok=False)

    for name in [
        "config.json",
        "lote_atual.json",
        "activity_catalog.json",
        "activity_overrides_current.json",
        "retificacao_pendente.json",
        "openai_api_key.json",
        "history.sqlite3",
    ]:
        _copy_file(CONFIG_DIR / name, backup / "appdata")

    for source in extra_files:
        _copy_file(Path(source), backup / "extras")

    if input_dir:
        _copy_tree_files(Path(input_dir), backup / "entrada_de_formularios", ["*.docx", "*.txt", "*.json"])
    if converted_dir:
        _copy_tree_files(Path(converted_dir), backup / "formularios_convertidos", ["*.txt", "*.json"])

    prune_backups()
    return backup
