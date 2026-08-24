# -*- coding: utf-8 -*-
"""Persistent multi-folder batch registry for the desktop app and worker."""
from __future__ import annotations

import json
import os
import re
import shutil
import time
import uuid
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Iterable, List


CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
BATCH_PATH = CONFIG_DIR / "lote_atual.json"


@dataclass
class BatchItem:
    id: str
    original_path: str
    internal_filename: str
    original_stem: str
    added_at: str
    source_kind: str

    @property
    def original(self) -> Path:
        return Path(self.original_path)


def _safe_stem(stem: str) -> str:
    safe = re.sub(r"[^\w.\-]+", "_", str(stem or ""), flags=re.UNICODE).strip("._")
    return safe or "formulario"


def _read_items() -> List[BatchItem]:
    try:
        payload = json.loads(BATCH_PATH.read_text(encoding="utf-8"))
    except Exception:
        return []
    raw_items = payload.get("items", []) if isinstance(payload, dict) else []
    result: List[BatchItem] = []
    for raw in raw_items:
        if not isinstance(raw, dict):
            continue
        try:
            result.append(
                BatchItem(
                    id=str(raw["id"]),
                    original_path=str(raw["original_path"]),
                    internal_filename=str(raw["internal_filename"]),
                    original_stem=str(raw.get("original_stem") or Path(str(raw["original_path"])).stem),
                    added_at=str(raw.get("added_at", "")),
                    source_kind=str(raw.get("source_kind", "selected")),
                )
            )
        except Exception:
            continue
    return result


def save_batch(items: Iterable[BatchItem]) -> Path:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    payload = {"version": 1, "items": [asdict(item) for item in items]}
    BATCH_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return BATCH_PATH


def load_batch(input_dir: Path, *, import_legacy: bool = True) -> List[BatchItem]:
    """Restore registered internal copies and optionally register manually placed Word files."""
    input_dir.mkdir(parents=True, exist_ok=True)
    items = _read_items()
    by_internal = {item.internal_filename.lower(): item for item in items}
    changed = False
    if import_legacy:
        for path in sorted(input_dir.glob("*.docx")):
            if not path.is_file() or path.name.startswith("~$") or path.name.lower() in by_internal:
                continue
            item = BatchItem(
                id=uuid.uuid4().hex,
                original_path=str(path.resolve()),
                internal_filename=path.name,
                original_stem=path.stem,
                added_at=time.strftime("%Y-%m-%d %H:%M:%S"),
                source_kind="legacy_internal",
            )
            items.append(item)
            by_internal[path.name.lower()] = item
            changed = True
    existing = [item for item in items if (input_dir / item.internal_filename).is_file()]
    if changed or len(existing) != len(items):
        save_batch(existing)
    return existing


def _internal_filename(source: Path, item_id: str) -> str:
    return f"{_safe_stem(source.stem)}__{item_id[:8]}{source.suffix.lower()}"


def add_sources(input_dir: Path, sources: Iterable[str | Path], *, source_kind: str = "selected") -> List[BatchItem]:
    """Add original Word files without replacing the current batch."""
    input_dir.mkdir(parents=True, exist_ok=True)
    items = load_batch(input_dir)
    by_original = {str(Path(item.original_path).resolve()).lower(): item for item in items}
    added: List[BatchItem] = []
    for value in sources:
        source = Path(value).resolve()
        if source.suffix.lower() != ".docx":
            raise ValueError(f"Arquivo nao e .docx: {source}")
        if not source.is_file():
            raise FileNotFoundError(f"Arquivo nao encontrado: {source}")
        original_key = str(source).lower()
        if original_key in by_original:
            added.append(by_original[original_key])
            continue
        item_id = uuid.uuid4().hex
        filename = _internal_filename(source, item_id)
        destination = input_dir / filename
        shutil.copy2(source, destination)
        item = BatchItem(
            id=item_id,
            original_path=str(source),
            internal_filename=filename,
            original_stem=source.stem,
            added_at=time.strftime("%Y-%m-%d %H:%M:%S"),
            source_kind=source_kind,
        )
        items.append(item)
        by_original[original_key] = item
        added.append(item)
    save_batch(items)
    return added


def remove_items(input_dir: Path, item_ids: Iterable[str]) -> List[BatchItem]:
    """Remove only internal copies; client Word files are never modified."""
    wanted = {str(item_id) for item_id in item_ids}
    items = load_batch(input_dir)
    kept: List[BatchItem] = []
    input_root = input_dir.resolve()
    for item in items:
        if item.id not in wanted:
            kept.append(item)
            continue
        internal = (input_dir / item.internal_filename).resolve()
        if internal.parent == input_root and internal.is_file():
            internal.unlink()
    save_batch(kept)
    return kept


def clear_batch(input_dir: Path) -> None:
    remove_items(input_dir, [item.id for item in load_batch(input_dir)])


def item_by_internal_filename(input_dir: Path) -> dict[str, BatchItem]:
    return {item.internal_filename.lower(): item for item in load_batch(input_dir)}

