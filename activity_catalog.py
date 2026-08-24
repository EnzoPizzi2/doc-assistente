# -*- coding: utf-8 -*-
"""Activity catalog helpers shared by the GUI and worker."""
from __future__ import annotations

import json
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Dict, Iterable, List, Mapping, MutableMapping

from app_runtime import app_resource_path


CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
CACHE_PATH = CONFIG_DIR / "activity_catalog.json"
PACKAGED_FILENAME = "activity_catalog.json"

DEFAULT_UNITS = [
    "m²",
    "UN",
    "m",
    "m³",
    "km",
    "km²",
    "ha",
    "h",
    "d",
    "kg",
    "t",
    "l",
    "kVA",
]

_ACTIVITY_RE = re.compile(r"^\s*([12](?:\.\d+){2,})\s*-\s*(.+?)\s*$")

DUPLICABLE_ACTIVITY_CODES = {
    "1.1.4",
    "2.1.3",
    "1.2.4",
    "2.2.4",
    "1.2.5",
    "2.2.5",
}


def activity_occurrences(code: str) -> int:
    return 2 if str(code).strip() in DUPLICABLE_ACTIVITY_CODES else 1


def activity_slot_id(code: str, occurrence: int = 1) -> str:
    return f"{str(code).strip()}#{max(int(occurrence or 1), 1)}"


def activity_slots(entries: Iterable[Mapping[str, object]]) -> List[Dict[str, object]]:
    slots: List[Dict[str, object]] = []
    for raw in entries:
        entry = normalize_entry(raw)
        code = entry["code"]
        if not code:
            continue
        max_occurrences = activity_occurrences(code)
        for occurrence in range(1, max_occurrences + 1):
            slots.append(
                {
                    **entry,
                    "occurrence": occurrence,
                    "max_occurrences": max_occurrences,
                    "slot_id": activity_slot_id(code, occurrence),
                }
            )
    return slots


def code_to_key(prefix: str, code: str, occurrence: int = 1) -> str:
    suffix = "" if int(occurrence or 1) <= 1 else f"__{int(occurrence)}"
    return f"{prefix}_{code.replace('.', '_')}{suffix}"


def key_to_code(key: str, prefix: str) -> str:
    raw = key[len(prefix) + 1 :]
    raw = re.sub(r"__\d+$", "", raw)
    return raw.replace("_", ".")


def code_sort_key(code: str) -> tuple[int, ...]:
    return tuple(int(part) for part in str(code).split(".") if part.isdigit())


def normalize_entry(entry: Mapping[str, object]) -> Dict[str, str]:
    code = str(entry.get("code", "")).strip()
    label = str(entry.get("label", "")).strip()
    if " - " in label and label.startswith(code):
        label = label.split(" - ", 1)[1].strip()
    unit = str(entry.get("default_unit", "") or "m²").strip()
    return {"code": code, "label": label, "default_unit": unit}


def normalize_catalog(data: Mapping[str, object]) -> Dict[str, object]:
    units = [str(unit).strip() for unit in (data.get("units", DEFAULT_UNITS) or DEFAULT_UNITS) if str(unit).strip()]
    for unit in DEFAULT_UNITS:
        if unit not in units:
            units.append(unit)
    catalog: Dict[str, object] = {
        "version": int(data.get("version", 1) or 1),
        "updated_at": str(data.get("updated_at", "")),
        "verified_at": str(data.get("verified_at", "")),
        "source": str(data.get("source", "")),
        "list_source": str(data.get("list_source", "")),
        "project": [],
        "execution": [],
        "units": units,
    }
    for section in ("project", "execution"):
        seen: set[str] = set()
        entries: List[Dict[str, str]] = []
        raw_entries = data.get(section, [])
        if not isinstance(raw_entries, list):
            raw_entries = []
        for raw in raw_entries:
            if not isinstance(raw, Mapping):
                continue
            entry = normalize_entry(raw)
            code = entry["code"]
            if not code or code in seen:
                continue
            seen.add(code)
            entries.append(entry)
        entries.sort(key=lambda item: code_sort_key(item["code"]))
        catalog[section] = entries
    return catalog


def catalog_path(base_dir: Path | None = None) -> Path:
    if base_dir is not None:
        direct = base_dir / PACKAGED_FILENAME
        internal = base_dir / "Sistema" / PACKAGED_FILENAME
        return internal if internal.exists() else direct
    return app_resource_path(PACKAGED_FILENAME)


def load_activity_catalog(base_dir: Path | None = None) -> Dict[str, object]:
    for path in (CACHE_PATH, catalog_path(base_dir)):
        try:
            if path.exists():
                data = json.loads(path.read_text(encoding="utf-8"))
                if isinstance(data, Mapping):
                    return normalize_catalog(data)
        except Exception:
            continue
    return normalize_catalog(
        {
            "version": 1,
            "updated_at": "",
            "source": "fallback",
            "project": [
                {"code": "1.1.4", "label": "Projeto de edifício efêmero ou instalações efêmeras", "default_unit": "m²"},
                {"code": "1.2.5", "label": "Projeto de estruturas mistas", "default_unit": "m²"},
                {"code": "1.5.5", "label": "Projeto de instalações prediais de prevenção e combate a incêndio", "default_unit": "m²"},
                {"code": "1.5.7", "label": "Projeto de instalações elétricas prediais de baixa tensão", "default_unit": "m²"},
            ],
            "execution": [
                {"code": "2.1.3", "label": "Execução de edifício efêmero ou instalações efêmeras", "default_unit": "m²"},
                {"code": "2.2.5", "label": "Execução de estruturas mistas", "default_unit": "m²"},
                {"code": "2.5.5", "label": "Execução de instalações prediais de prevenção e combate a incêndio", "default_unit": "m²"},
                {"code": "2.5.7", "label": "Execução de instalações elétricas prediais de baixa tensão", "default_unit": "m²"},
            ],
        }
    )


def save_activity_catalog(catalog: Mapping[str, object], path: Path | None = None) -> Path:
    target = path or CACHE_PATH
    target.parent.mkdir(parents=True, exist_ok=True)
    normalized = normalize_catalog(catalog)
    if not normalized.get("updated_at"):
        normalized["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    target.write_text(json.dumps(normalized, ensure_ascii=False, indent=2), encoding="utf-8")
    return target


def section_for_prefix(prefix: str) -> str:
    return "project" if prefix == "projeto" else "execution"


def codes_for_prefix(prefix: str, raw: Mapping[str, str] | None = None, base_dir: Path | None = None) -> List[str]:
    section = section_for_prefix(prefix)
    catalog = load_activity_catalog(base_dir)
    codes = [str(item.get("code", "")) for item in catalog.get(section, []) if isinstance(item, Mapping)]
    if raw:
        pattern = re.compile(rf"^{re.escape(prefix)}_(\d+(?:_\d+)+)(?:__\d+)?$")
        for key in raw:
            m = pattern.match(key)
            if m:
                codes.append(m.group(1).replace("_", "."))
    seen: set[str] = set()
    result: List[str] = []
    for code in sorted((c for c in codes if c), key=code_sort_key):
        if code not in seen:
            seen.add(code)
            result.append(code)
    return result


def entries_for_prefix(prefix: str, raw: Mapping[str, str] | None = None, base_dir: Path | None = None) -> List[Dict[str, str]]:
    section = section_for_prefix(prefix)
    catalog = load_activity_catalog(base_dir)
    by_code: MutableMapping[str, Dict[str, str]] = {}
    for item in catalog.get(section, []):
        if isinstance(item, Mapping):
            entry = normalize_entry(item)
            if entry["code"]:
                by_code[entry["code"]] = entry
    for code in codes_for_prefix(prefix, raw=raw, base_dir=base_dir):
        by_code.setdefault(code, {"code": code, "label": f"Atividade {code}", "default_unit": "m²"})
    return [by_code[code] for code in sorted(by_code, key=code_sort_key)]


def catalog_from_option_texts(project_options: Iterable[str], execution_options: Iterable[str], source: str = "portal") -> Dict[str, object]:
    def parse(options: Iterable[str]) -> List[Dict[str, str]]:
        found: Dict[str, str] = {}
        for option in options:
            text = re.sub(r"\s+", " ", str(option or "")).strip()
            m = _ACTIVITY_RE.match(text)
            if not m:
                continue
            found[m.group(1)] = m.group(2)
        leaf_codes = [
            code for code in found
            if not any(other != code and other.startswith(code + ".") for other in found)
        ]
        return [
            {"code": code, "label": found[code], "default_unit": "m²"}
            for code in sorted(leaf_codes, key=code_sort_key)
        ]

    return normalize_catalog(
        {
            "version": 1,
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "source": source,
            "project": parse(project_options),
            "execution": parse(execution_options),
            "units": DEFAULT_UNITS,
        }
    )
