# -*- coding: utf-8 -*-
"""Helpers to update DOCX RRT forms without changing the client's original file."""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

from docx import Document


CAMPO_RE = re.compile(r"Campo\s+interno\s*:\s*([A-Za-z_][A-Za-z0-9_]*)", re.I)


class RrtFormUpdateError(RuntimeError):
    """Raised when a DOCX form cannot be updated safely."""


def _cell_text(cell) -> str:
    lines: list[str] = []
    for paragraph in cell.paragraphs:
        lines.append(paragraph.text.rstrip())
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines).strip()


def _set_cell_text(cell, value: str) -> None:
    cell.text = str(value or "").strip()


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


def fill_description_in_form(
    source_docx: str | Path,
    description: str,
    output_dir: str | Path,
    *,
    timestamp: str | None = None,
) -> Path:
    """Copy a Word RRT form and fill its descricao_servico internal field."""
    source = Path(source_docx).resolve()
    if not source.is_file():
        raise RrtFormUpdateError(f"Formulario Word nao encontrado: {source}")
    if source.suffix.lower() != ".docx":
        raise RrtFormUpdateError("Selecione um formulario RRT em .docx.")
    text = str(description or "").strip()
    if not text:
        raise RrtFormUpdateError("O descritivo gerado esta vazio.")

    destination_dir = Path(output_dir).resolve()
    destination_dir.mkdir(parents=True, exist_ok=True)
    stamp = timestamp or datetime.now().strftime("%Y%m%d_%H%M%S")
    destination = _unique_path(destination_dir, f"{source.stem}__com_descritivo_{stamp}.docx")

    document = Document(str(source))
    updated = False
    for table in document.tables:
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            label = _cell_text(row.cells[0])
            match = CAMPO_RE.search(label)
            if not match:
                continue
            if match.group(1).strip() == "descricao_servico":
                _set_cell_text(row.cells[-1], text)
                updated = True

    if not updated:
        raise RrtFormUpdateError(
            "Nao encontrei o campo interno descricao_servico no formulario. "
            "Use um modelo RRT com esse campo para inserir o descritivo automaticamente."
        )

    document.save(str(destination))
    return destination
