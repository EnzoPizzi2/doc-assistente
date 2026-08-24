# -*- coding: utf-8 -*-
"""Create clean DOCX forms from the packaged templates."""
from __future__ import annotations

import re
import shutil
import time
from pathlib import Path
from typing import Dict, Mapping, Tuple

from docx import Document

from app_runtime import (
    app_created_forms_history_dir,
    app_input_dir,
    app_models_dir,
)


CAMPO_RE = re.compile(r"Campo\s+interno\s*:\s*([A-Za-z_][A-Za-z0-9_]*)", re.I)

DEFAULT_VALUES = {
    "forma_participacao": "INDIVIDUAL",
    "contratante_cadastrado_cau": "nao",
    "contratante_uf": "SP",
    "contratante_pais": "Brasil",
    "obra_uf": "SP",
    "obra_pais": "Brasil",
    "ponto_aereo": "nao",
    "valor_honorarios": "130,68",
    "justificativa_valor": "",
}


def template_path(tipo: str, models_dir: Path | None = None) -> Path:
    if tipo not in {"simples", "minimo"}:
        raise ValueError("Tipo de RRT deve ser simples ou minimo.")
    return (models_dir or app_models_dir()) / f"formulario_rrt_{tipo}_exemplo_limpo.docx"


def _unique_path(directory: Path, filename: str) -> Path:
    candidate = directory / filename
    if not candidate.exists():
        return candidate
    path = Path(filename)
    index = 1
    while True:
        candidate = directory / f"{path.stem}_{index}{path.suffix}"
        if not candidate.exists():
            return candidate
        index += 1


def _set_cell_text(cell, value: str) -> None:
    cell.text = str(value or "")


def create_formulario(
    tipo: str,
    values: Mapping[str, str],
    *,
    input_dir: Path | None = None,
    history_dir: Path | None = None,
    models_dir: Path | None = None,
    timestamp: str | None = None,
) -> Tuple[Path, Path]:
    """Create a DOCX in the active input folder and a recovery copy in history."""
    source = template_path(tipo, models_dir)
    if not source.is_file():
        raise FileNotFoundError(f"Modelo Word nao encontrado: {source}")

    destination_dir = input_dir or app_input_dir()
    archive_dir = history_dir or app_created_forms_history_dir()
    destination_dir.mkdir(parents=True, exist_ok=True)
    archive_dir.mkdir(parents=True, exist_ok=True)

    stamp = timestamp or time.strftime("%Y%m%d_%H%M%S")
    filename = f"formulario_rrt_{tipo}_{stamp}.docx"
    destination = _unique_path(destination_dir, filename)

    document = Document(str(source))
    final_values: Dict[str, str] = dict(DEFAULT_VALUES)
    final_values.update({str(key): str(value or "") for key, value in values.items()})
    final_values["tipo_rrt"] = tipo

    found: set[str] = set()
    for table in document.tables:
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            label = "\n".join(paragraph.text for paragraph in row.cells[0].paragraphs)
            match = CAMPO_RE.search(label)
            if not match:
                continue
            key = match.group(1)
            found.add(key)
            _set_cell_text(row.cells[-1], final_values.get(key, ""))

    required_structure = {"tipo_rrt", "forma_participacao", "descricao_servico", "numero_contrato"}
    missing = sorted(required_structure - found)
    if missing:
        raise ValueError("Modelo Word incompleto. Campos ausentes: " + ", ".join(missing))

    document.save(str(destination))
    archived = _unique_path(archive_dir, destination.name)
    shutil.copy2(destination, archived)
    return destination, archived
