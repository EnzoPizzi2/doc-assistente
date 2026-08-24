# -*- coding: utf-8 -*-
"""Generate and fill company memorial calculation spreadsheets."""
from __future__ import annotations

import json
import re
import shutil
import unicodedata
from datetime import datetime
from pathlib import Path
from typing import Any, Mapping

from openpyxl.cell.cell import MergedCell
from openpyxl import load_workbook

from memorial_ai_generator import (
    CALCULO_PROMPT_FILENAME,
    DEFAULT_MODEL,
    MemorialAiError,
    RESPONSES_URL,
    _delete_uploaded_file,
    _extract_response_text,
    _reference_dir,
    _request_with_retries,
    _summarize_workbook,
    _upload_file,
    build_memorial_reference_context,
    load_company_prompt,
    safe_filename,
    validate_pdf,
)


MODEL_2025 = "MODELO_2025_ESTRUTURA_AEREA"
MODEL_GL = "MODELO_GL_1_A_4_ESTRUTURAS"

PAVILION_MODELS: dict[str, dict[str, str]] = {
    MODEL_GL: {
        "label": "Memorial de Calculo DOC - Sao Paulo Expo / Distrito Anhembi / Rio Centro - RJ",
        "filename": "padrao_doc_estruturas_1_a_4.xlsm",
    },
    MODEL_2025: {
        "label": "Memorial de Calculo 2025 - Expo Transamerica / Expo Center Norte / Outros",
        "filename": "padrao_2025_estrutura_aerea.xlsx",
    },
}


def memorial_template_path(model_key: str) -> Path:
    model = PAVILION_MODELS.get(model_key)
    if not model:
        raise MemorialAiError(f"Padrao de planilha desconhecido: {model_key}")
    folder = _reference_dir()
    if not folder:
        raise MemorialAiError("Pasta interna de modelos do memorial de calculo nao encontrada.")
    path = folder / model["filename"]
    if not path.is_file():
        raise MemorialAiError(f"Planilha modelo interna nao encontrada: {path}")
    return path


def validate_spreadsheet_template(path: str | Path) -> Path:
    template = Path(path).resolve()
    if not template.is_file():
        raise MemorialAiError("Planilha modelo nao encontrada.")
    if template.suffix.lower() not in {".xlsx", ".xlsm"}:
        raise MemorialAiError("Selecione uma planilha modelo .xlsx ou .xlsm.")
    if template.stat().st_size <= 0:
        raise MemorialAiError("Planilha modelo vazia.")
    return template


def _normalize(value: object) -> str:
    text = str(value or "").strip().lower()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _as_number(value: object, *, default: float | None = None) -> float | None:
    if value is None or value == "":
        return default
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(".", "").replace(",", ".")
    text = re.sub(r"[^0-9.+-]+", "", text)
    if not text:
        return default
    try:
        return float(text)
    except ValueError:
        return default


def _as_int_or_float(value: object) -> int | float | None:
    number = _as_number(value)
    if number is None:
        return None
    if abs(number - round(number)) < 0.000001:
        return int(round(number))
    return round(number, 4)


def _unit_2025(value: object) -> str:
    text = _normalize(value)
    if "m2" in text or "metro quadrado" in text or text in {"m", "m²"}:
        return "M2"
    if "ml" in text or "kg m" in text or "metro linear" in text:
        return "ML"
    return "Unidade"


def _unit_gl(value: object) -> str:
    text = _normalize(value)
    if "m2" in text or "metro quadrado" in text:
        return "kg/m2"
    if "ml" in text or "kg m" in text or "metro linear" in text:
        return "kg/m"
    return "kg/unidade"


def _clean_json_text(text: str) -> str:
    cleaned = text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
    if not match:
        raise MemorialAiError("A OpenAI nao retornou JSON utilizavel para preencher a planilha.")
    return match.group(0)


def _parse_payload(text: str) -> dict[str, Any]:
    try:
        payload = json.loads(_clean_json_text(text))
    except json.JSONDecodeError as exc:
        raise MemorialAiError(f"A OpenAI retornou JSON invalido: {exc}") from exc
    if not isinstance(payload, dict):
        raise MemorialAiError("A OpenAI retornou um JSON que nao e objeto.")
    estruturas = payload.get("estruturas")
    if not isinstance(estruturas, list):
        raise MemorialAiError("O JSON nao trouxe a lista 'estruturas'.")
    return payload


def _build_spreadsheet_prompt(
    *,
    base_prompt: str,
    selected_model: str,
    template: Path,
    project_pdf: Path,
    support_pdf: Path | None,
    extra_text: str,
) -> str:
    schema = {
        "modelo": selected_model,
        "dados_gerais": {
            "evento": "",
            "expositor": "",
            "montadora": "",
            "localizacao": "",
            "responsavel_tecnico": "",
            "crea_cau": "",
            "art_rrt": "",
            "data_evento": "",
            "data_montagem": "",
        },
        "descricao": "",
        "estruturas": [
            {
                "nome": "",
                "repeticao": 1,
                "local": "",
                "peso_liberado_por_ponto": 50,
                "pontos_solicitados": 0,
                "margem_seguranca": 0.2,
                "estrutura_apoiada_percentual": 0,
                "observacoes": "",
                "itens": [
                    {
                        "nome": "",
                        "quantidade": 0,
                        "peso_unitario": None,
                        "unidade_medida": "M2 | ML | Unidade | kg/m2 | kg/m | kg/unidade",
                    }
                ],
            }
        ],
        "pendencias": [],
    }
    parts = [
        base_prompt,
        "INSTRUCAO OBRIGATORIA PARA O DOC ASSISTENTE:",
        "Voce NAO deve gerar PDF, Markdown, texto final ou link. Retorne SOMENTE JSON valido.",
        "O programa local preenchera a planilha Excel informada pelo usuario e preservara formulas/formatacao.",
        f"Padrao de memorial escolhido pelo usuario: {selected_model}",
        f"Planilha base escolhida: {template.name}",
        f"PDF do projeto analisado: {project_pdf.name}",
        f"PDF complementar/manual: {support_pdf.name if support_pdf else 'nao enviado'}",
        "Schema obrigatorio:",
        json.dumps(schema, ensure_ascii=False, indent=2),
        "Regras para o JSON:",
        "- Use apenas dados identificados no projeto, manual, planilha ou exemplos.",
        "- Se nao souber um campo, use string vazia e registre em pendencias.",
        "- Em itens, use nomes iguais ou muito proximos aos nomes da planilha quando possivel.",
        "- Quantidade deve ser numerica. Peso unitario deve ser numerico quando identificado; caso contrario use null.",
        "- pontos_solicitados deve ser numerico quando identificado; caso contrario 0.",
        "- Nao coloque comentarios fora do JSON.",
        "Resumo da planilha escolhida:",
        _summarize_workbook(template, max_rows=28, max_cols=12),
        "Exemplos estruturados reais extraidos das planilhas preenchidas:",
        _reference_examples_text(),
        "Use estes exemplos para seguir a mesma forma de nomear estruturas, lancar pontos, materiais, quantidades e pesos.",
        "Se o projeto analisado for o mesmo projeto de um exemplo, reproduza os dados do exemplo correspondente.",
        "Referencias internas da empresa:",
        build_memorial_reference_context(),
    ]
    if extra_text.strip():
        parts.extend(["Dados complementares do usuario:", extra_text.strip()])
    return "\n\n".join(parts)


def generate_memorial_spreadsheet_payload(
    *,
    api_key: str,
    model: str,
    project_pdf: str | Path,
    template_path: str | Path,
    pavilion_model: str,
    support_pdf: str | Path | None = None,
    extra_text: str = "",
    timeout_seconds: int = 240,
) -> dict[str, Any]:
    key = str(api_key or "").strip()
    if not key:
        raise MemorialAiError("Informe uma chave OpenAI ou configure OPENAI_API_KEY.")
    project = validate_pdf(project_pdf, "Projeto/pre-detalhamento")
    template = validate_spreadsheet_template(template_path)
    support: Path | None = None
    if str(support_pdf or "").strip():
        support = validate_pdf(str(support_pdf), "PDF complementar/manual")
    prompt = load_company_prompt(CALCULO_PROMPT_FILENAME)

    content: list[dict[str, object]] = []
    uploaded_file_ids: list[str] = []

    def add_uploaded(path: Path, label: str) -> None:
        try:
            file_id = _upload_file(key, path, timeout_seconds=timeout_seconds)
        except MemorialAiError as exc:
            raise MemorialAiError(f"Falha ao enviar {label} para a OpenAI: {exc}") from exc
        uploaded_file_ids.append(file_id)
        content.append({"type": "input_file", "file_id": file_id})

    add_uploaded(project, f"projeto ({project.name})")
    if support:
        add_uploaded(support, f"PDF complementar/manual ({support.name})")
    content.append(
        {
            "type": "input_text",
            "text": _build_spreadsheet_prompt(
                base_prompt=prompt,
                selected_model=pavilion_model,
                template=template,
                project_pdf=project,
                support_pdf=support,
                extra_text=extra_text,
            ),
        }
    )
    try:
        body = {
            "model": str(model or DEFAULT_MODEL).strip() or DEFAULT_MODEL,
            "input": [{"role": "user", "content": content}],
            "reasoning": {"effort": "medium"},
            "max_output_tokens": 10000,
        }
        import urllib.request

        request = urllib.request.Request(
            RESPONSES_URL,
            data=json.dumps(body).encode("utf-8"),
            headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
            method="POST",
        )
        response = _request_with_retries(request, timeout_seconds=timeout_seconds)
        return _parse_payload(_extract_response_text(response))
    finally:
        for file_id in uploaded_file_ids:
            _delete_uploaded_file(key, file_id)


def _payload_model(payload: Mapping[str, Any], fallback: str) -> str:
    value = str(payload.get("modelo") or fallback).strip()
    if value in PAVILION_MODELS:
        return value
    return fallback if fallback in PAVILION_MODELS else MODEL_2025


def _dados(payload: Mapping[str, Any]) -> Mapping[str, Any]:
    value = payload.get("dados_gerais")
    return value if isinstance(value, Mapping) else {}


def _structures(payload: Mapping[str, Any]) -> list[Mapping[str, Any]]:
    result: list[Mapping[str, Any]] = []
    for item in payload.get("estruturas") or []:
        if isinstance(item, Mapping):
            result.append(item)
    return result


def _items(structure: Mapping[str, Any]) -> list[Mapping[str, Any]]:
    result: list[Mapping[str, Any]] = []
    for item in structure.get("itens") or []:
        if isinstance(item, Mapping):
            result.append(item)
    return result


def _reference_gl_payload(folder: Path) -> dict[str, Any] | None:
    path = folder / "exemplo_gl_1_a_4_lacerda.xlsm"
    if not path.is_file():
        return None
    try:
        wb = load_workbook(path, data_only=False, keep_vba=True)
        ws = wb["Estruturas 1-4"]
    except Exception:
        return None
    blocks = [
        ("C19", "H19", "F108", "H108", "F110", "G103", "G105", "B", "D", "F", "G", range(22, 102)),
        ("K19", "P19", "N108", "P108", "N110", "O103", "O105", "J", "L", "N", "O", range(22, 102)),
    ]
    structures: list[dict[str, Any]] = []
    for name_cell, rep_cell, local_cell, capacity_cell, points_cell, margin_cell, supported_cell, item_col, qty_col, weight_col, unit_col, rows in blocks:
        if not ws[name_cell].value:
            continue
        items: list[dict[str, Any]] = []
        for row in rows:
            quantity = ws[f"{qty_col}{row}"].value
            if quantity in (None, "", 0):
                continue
            items.append(
                {
                    "nome": ws[f"{item_col}{row}"].value,
                    "quantidade": quantity,
                    "peso_unitario": ws[f"{weight_col}{row}"].value,
                    "unidade_medida": ws[f"{unit_col}{row}"].value,
                }
            )
        structures.append(
            {
                "nome": ws[name_cell].value,
                "repeticao": ws[rep_cell].value,
                "local": ws[local_cell].value,
                "peso_liberado_por_ponto": ws[capacity_cell].value,
                "pontos_solicitados": ws[points_cell].value,
                "margem_seguranca": ws[margin_cell].value,
                "estrutura_apoiada_percentual": ws[supported_cell].value,
                "itens": items,
            }
        )
    return {
        "modelo": MODEL_GL,
        "arquivo_exemplo": path.name,
        "dados_gerais": {
            "evento": ws["C5"].value,
            "expositor": ws["H5"].value,
            "montadora": ws["L5"].value,
            "localizacao": ws["P5"].value,
            "responsavel_tecnico": ws["C6"].value,
            "crea_cau": ws["H6"].value,
            "art_rrt": ws["L6"].value,
            "data_evento": str(ws["P6"].value or ""),
        },
        "descricao": ws["B9"].value,
        "estruturas": structures,
    }


def _reference_2025_payload(folder: Path) -> dict[str, Any] | None:
    path = folder / "exemplo_2025_socesp_astrazeneca.xlsx"
    if not path.is_file():
        return None
    try:
        wb = load_workbook(path, data_only=False)
        ws = wb.worksheets[0]
    except Exception:
        return None
    structures: list[dict[str, Any]] = []
    for header_row, end_row in ((9, 28), (33, 46)):
        name_row = header_row + 1
        points_row = header_row + 3
        item_header = header_row + 4
        margin_row = end_row + 2
        items: list[dict[str, Any]] = []
        for row in range(item_header + 1, end_row + 1):
            quantity = ws[f"C{row}"].value
            if quantity in (None, "", 0):
                continue
            items.append(
                {
                    "nome": ws[f"B{row}"].value,
                    "quantidade": quantity,
                    "peso_unitario": ws[f"D{row}"].value,
                    "unidade_medida": ws[f"E{row}"].value,
                }
            )
        structures.append(
            {
                "nome": ws[f"B{name_row}"].value,
                "repeticao": ws[f"C{name_row}"].value,
                "pontos_solicitados": ws[f"F{points_row}"].value,
                "margem_seguranca": ws[f"D{margin_row}"].value,
                "itens": items,
            }
        )
    return {
        "modelo": MODEL_2025,
        "arquivo_exemplo": path.name,
        "dados_gerais": {
            "evento": ws["B5"].value,
            "art_rrt": ws["C5"].value,
            "data_evento": ws["H5"].value,
            "data_montagem": ws["I5"].value,
        },
        "descricao": "",
        "estruturas": structures,
    }


def _reference_examples_text() -> str:
    folder = _reference_dir()
    if not folder:
        return "Exemplos estruturados indisponiveis."
    examples = [payload for payload in (_reference_gl_payload(folder), _reference_2025_payload(folder)) if payload]
    if not examples:
        return "Exemplos estruturados indisponiveis."
    return json.dumps(examples, ensure_ascii=False, indent=2, default=str)


def _find_matching_or_blank_row(ws, *, item_col: str, weight_col: str, rows: range, item_name: str) -> int | None:
    wanted = _normalize(item_name)
    blank: int | None = None
    best: int | None = None
    best_score = 0

    def score_match(current_norm: str) -> int:
        if not wanted or not current_norm:
            return 0
        if wanted == current_norm:
            return 1000
        wanted_tokens = set(wanted.split())
        current_tokens = set(current_norm.split())
        common = wanted_tokens & current_tokens
        score = 0
        if wanted in current_norm or current_norm in wanted:
            score += min(len(wanted), len(current_norm))
        if common:
            score += len(common) * 12
            score -= abs(len(wanted_tokens) - len(current_tokens))
        # Company convention: voil is usually launched in the generic tecido line.
        if "voil" in wanted_tokens and {"tecido", "lycra"}.issubset(current_tokens):
            score += 18
        return score

    for row in rows:
        current = ws[f"{item_col}{row}"].value
        current_norm = _normalize(current)
        if not current_norm:
            if blank is None:
                blank = row
            continue
        score = score_match(current_norm)
        if score >= 1000:
            return row
        if score > best_score:
            best = row
            best_score = score
    if best is not None and best_score >= 10:
        return best
    return blank


def _is_formula(value: object) -> bool:
    return isinstance(value, str) and value.startswith("=")


def _set_cell(ws, coordinate: str, value: object) -> bool:
    cell = ws[coordinate]
    if isinstance(cell, MergedCell):
        return False
    cell.value = value
    return True


def _set_item(
    ws,
    *,
    row: int,
    item: Mapping[str, Any],
    item_col: str,
    qty_col: str,
    weight_col: str,
    unit_col: str,
    total_col: str,
    unit_formatter,
) -> None:
    name = str(item.get("nome") or "")
    if name.strip():
        _set_cell(ws, f"{item_col}{row}", name)
    quantity = _as_int_or_float(item.get("quantidade"))
    if quantity is not None:
        _set_cell(ws, f"{qty_col}{row}", quantity)
    weight = _as_number(item.get("peso_unitario"))
    if weight is not None:
        _set_cell(ws, f"{weight_col}{row}", weight)
    if item.get("unidade_medida"):
        unit_value = unit_formatter(item.get("unidade_medida"))
        current_unit = _normalize(ws[f"{unit_col}{row}"].value)
        if unit_value and current_unit in {"", "selecionar"}:
            _set_cell(ws, f"{unit_col}{row}", unit_value)
    total_cell = ws[f"{total_col}{row}"]
    if not isinstance(total_cell, MergedCell) and total_cell.value in (None, ""):
        total_cell.value = f"={qty_col}{row}*{weight_col}{row}"


def _fill_common_header_2025(ws, dados: Mapping[str, Any]) -> None:
    for cell in ("B5", "C5", "H5", "I5"):
        _set_cell(ws, cell, None)
    if dados.get("evento"):
        _set_cell(ws, "B5", dados.get("evento"))
    if dados.get("art_rrt"):
        _set_cell(ws, "C5", dados.get("art_rrt"))
    if dados.get("data_evento"):
        _set_cell(ws, "H5", dados.get("data_evento"))
    if dados.get("data_montagem"):
        _set_cell(ws, "I5", dados.get("data_montagem"))


def _find_2025_blocks(ws) -> list[dict[str, Any]]:
    blocks: list[dict[str, Any]] = []
    for row in range(1, ws.max_row + 1):
        if "nome da estrutura" not in _normalize(ws[f"B{row}"].value):
            continue
        name_row = row + 1
        points_row = row + 3
        header_row = row + 4
        end_row = None
        for candidate in range(header_row + 1, ws.max_row + 1):
            if "total de equipamento" in _normalize(ws[f"B{candidate}"].value):
                end_row = candidate - 1
                break
        if end_row is None:
            continue
        blocks.append(
            {
                "name_cell": f"B{name_row}",
                "rep_cell": f"C{name_row}",
                "points_cell": f"F{points_row}",
                "margin_cell": f"D{end_row + 2}",
                "rows": range(header_row + 1, end_row + 1),
            }
        )
    return blocks


def _clear_2025_blocks(ws, blocks: list[dict[str, Any]]) -> None:
    for block in blocks:
        _set_cell(ws, block["name_cell"], None)
        _set_cell(ws, block["rep_cell"], None)
        _set_cell(ws, block["points_cell"], None)
        for row in block["rows"]:
            if _normalize(ws[f"B{row}"].value) and not _as_number(ws[f"D{row}"].value):
                continue
            _set_cell(ws, f"C{row}", None)


def _fill_2025(ws, payload: Mapping[str, Any]) -> None:
    _fill_common_header_2025(ws, _dados(payload))
    blocks = _find_2025_blocks(ws)
    _clear_2025_blocks(ws, blocks)
    for block, structure in zip(blocks, _structures(payload)):
        _set_cell(ws, block["name_cell"], str(structure.get("nome") or "Estrutura").strip() or "Estrutura")
        rep = _as_int_or_float(structure.get("repeticao"))
        if rep is not None:
            _set_cell(ws, block["rep_cell"], rep)
        points = _as_int_or_float(structure.get("pontos_solicitados"))
        if points is not None and points > 0:
            _set_cell(ws, block["points_cell"], points)
        margin = _as_number(structure.get("margem_seguranca"))
        if margin is not None and margin >= 0:
            _set_cell(ws, block["margin_cell"], margin)
        for item in _items(structure):
            row = _find_matching_or_blank_row(
                ws,
                item_col="B",
                weight_col="D",
                rows=block["rows"],
                item_name=str(item.get("nome") or ""),
            )
            if row is None:
                continue
            _set_item(
                ws,
                row=row,
                item=item,
                item_col="B",
                qty_col="C",
                weight_col="D",
                unit_col="E",
                total_col="F",
                unit_formatter=_unit_2025,
            )


GL_BLOCKS = [
    {
        "name_cell": "C19",
        "rep_cell": "H19",
        "rows": range(22, 102),
        "item_col": "B",
        "qty_col": "D",
        "weight_col": "F",
        "unit_col": "G",
        "total_col": "H",
        "margin_cell": "G103",
        "supported_cell": "G105",
        "local_cell": "F108",
        "point_capacity_cell": "H108",
        "points_cell": "F110",
    },
    {
        "name_cell": "K19",
        "rep_cell": "P19",
        "rows": range(22, 102),
        "item_col": "J",
        "qty_col": "L",
        "weight_col": "N",
        "unit_col": "O",
        "total_col": "P",
        "margin_cell": "O103",
        "supported_cell": "O105",
        "local_cell": "N108",
        "point_capacity_cell": "P108",
        "points_cell": "N110",
    },
    {
        "name_cell": "C130",
        "rep_cell": "H130",
        "rows": range(133, 213),
        "item_col": "B",
        "qty_col": "D",
        "weight_col": "F",
        "unit_col": "G",
        "total_col": "H",
        "margin_cell": "G214",
        "supported_cell": "G216",
        "local_cell": "F219",
        "point_capacity_cell": "H219",
        "points_cell": "F221",
    },
    {
        "name_cell": "K130",
        "rep_cell": "P130",
        "rows": range(133, 213),
        "item_col": "J",
        "qty_col": "L",
        "weight_col": "N",
        "unit_col": "O",
        "total_col": "P",
        "margin_cell": "O214",
        "supported_cell": "O216",
        "local_cell": "N219",
        "point_capacity_cell": "P219",
        "points_cell": "N221",
    },
]


def _fill_common_header_gl(ws, dados: Mapping[str, Any], description: str) -> None:
    mapping = {
        "C5": "evento",
        "H5": "expositor",
        "L5": "montadora",
        "P5": "localizacao",
        "C6": "responsavel_tecnico",
        "H6": "crea_cau",
        "L6": "art_rrt",
        "P6": "data_evento",
    }
    for cell, key in mapping.items():
        value = dados.get(key)
        if value:
            _set_cell(ws, cell, value)
    if description:
        _set_cell(ws, "B9", description)


def _repair_gl_fourth_block(ws) -> None:
    for target_row, source_row in zip(range(133, 213), range(22, 102)):
        if _as_number(ws[f"N{target_row}"].value) is None:
            source_weight = ws[f"N{source_row}"].value
            if _as_number(source_weight) is not None:
                _set_cell(ws, f"N{target_row}", source_weight)
        if _normalize(ws[f"O{target_row}"].value) in {"selecionar", ""}:
            source_unit = ws[f"O{source_row}"].value
            if source_unit:
                _set_cell(ws, f"O{target_row}", source_unit)
        if ws[f"P{target_row}"].value in (None, "") or _is_formula(ws[f"P{target_row}"].value):
            _set_cell(ws, f"P{target_row}", f"=L{target_row}*N{target_row}")


def _clear_gl_blocks(ws) -> None:
    for block in GL_BLOCKS:
        for row in block["rows"]:
            _set_cell(ws, f"{block['qty_col']}{row}", None)


def _fill_gl(ws, payload: Mapping[str, Any]) -> None:
    _repair_gl_fourth_block(ws)
    _fill_common_header_gl(ws, _dados(payload), str(payload.get("descricao") or ""))
    _clear_gl_blocks(ws)
    for block, structure in zip(GL_BLOCKS, _structures(payload)):
        _set_cell(ws, block["name_cell"], str(structure.get("nome") or "Estrutura").strip() or "Estrutura")
        rep = _as_int_or_float(structure.get("repeticao"))
        if rep is not None:
            _set_cell(ws, block["rep_cell"], rep)
        points = _as_int_or_float(structure.get("pontos_solicitados"))
        if points is not None and points > 0:
            _set_cell(ws, block["points_cell"], points)
        margin = _as_number(structure.get("margem_seguranca"))
        if margin is not None and margin >= 0:
            _set_cell(ws, block["margin_cell"], margin)
        supported = _as_number(structure.get("estrutura_apoiada_percentual"))
        if supported is not None and supported >= 0:
            _set_cell(ws, block["supported_cell"], supported / 100 if supported > 1 else supported)
        capacity = _as_number(structure.get("peso_liberado_por_ponto"))
        if capacity is not None and capacity > 0:
            _set_cell(ws, block["point_capacity_cell"], capacity)
        if structure.get("local"):
            _set_cell(ws, block["local_cell"], str(structure.get("local")).strip())
        for item in _items(structure):
            row = _find_matching_or_blank_row(
                ws,
                item_col=str(block["item_col"]),
                weight_col=str(block["weight_col"]),
                rows=block["rows"],
                item_name=str(item.get("nome") or ""),
            )
            if row is None:
                continue
            _set_item(
                ws,
                row=row,
                item=item,
                item_col=str(block["item_col"]),
                qty_col=str(block["qty_col"]),
                weight_col=str(block["weight_col"]),
                unit_col=str(block["unit_col"]),
                total_col=str(block["total_col"]),
                unit_formatter=_unit_gl,
            )


def fill_memorial_workbook(
    *,
    template_path: str | Path,
    payload: Mapping[str, Any],
    output_dir: str | Path,
    pavilion_model: str,
) -> Path:
    template = validate_spreadsheet_template(template_path)
    model_key = _payload_model(payload, pavilion_model)
    output = Path(output_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    keep_vba = template.suffix.lower() == ".xlsm"
    workbook = load_workbook(template, data_only=False, keep_vba=keep_vba)
    if model_key == MODEL_GL:
        if "Estruturas 1-4" not in workbook.sheetnames:
            raise MemorialAiError("A planilha escolhida nao possui a aba 'Estruturas 1-4'.")
        _fill_gl(workbook["Estruturas 1-4"], payload)
    else:
        sheet = workbook.worksheets[0]
        _fill_2025(sheet, payload)
    dados = _dados(payload)
    stem_source = dados.get("evento") or dados.get("expositor") or template.stem
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    suffix = ".xlsm" if keep_vba else ".xlsx"
    destination = output / f"memorial_calculo_{safe_filename(str(stem_source))}_{timestamp}{suffix}"
    workbook.save(destination)
    return destination


def copy_internal_template(model_key: str, destination: str | Path) -> Path:
    source = memorial_template_path(model_key)
    dest_dir = Path(destination).resolve()
    dest_dir.mkdir(parents=True, exist_ok=True)
    target = dest_dir / source.name
    shutil.copy2(source, target)
    return target
