# -*- coding: utf-8 -*-
"""Generate anti-flame event documentation from reusable templates."""
from __future__ import annotations

import json
import os
import re
import shutil
import unicodedata
from dataclasses import dataclass, asdict
from datetime import datetime
from pathlib import Path
from typing import Iterable, Mapping

import fitz
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt

from app_runtime import (
    app_antichamas_output_dir,
    app_antichamas_templates_dir,
    app_created_forms_history_dir,
    app_browser_dir,
    app_input_dir,
    runtime_integrity_issues,
)
from atualizar_txt_por_word import read_word_form
from batch_state import add_sources
from activity_catalog import activity_slots, code_to_key, entries_for_prefix
from formulario_creator import create_formulario
from memorial_ai_generator import export_docx_to_pdf


TEMPLATE_IGNIFUGACAO = "atestado_ignifugacao_modelo.docx"
TEMPLATE_ANEXO_Q = "anexo_q_cmar_modelo.docx"
TEMPLATE_MATERIAIS = "atestado_materiais_acabamento_modelo.docx"
TEMPLATE_CERTIFICADO = "certificado_antichamas_modelo.pdf"
PROFESSIONAL_NAME = os.environ.get(
    "DOC_ASSISTENTE_PROFISSIONAL_NOME",
    "PROFISSIONAL DEMONSTRACAO",
).strip()
PROFESSIONAL_REGISTRATION = os.environ.get(
    "DOC_ASSISTENTE_PROFISSIONAL_REGISTRO",
    "CAU A000000-0",
).strip()


class AntiChamasError(RuntimeError):
    """Raised when anti-flame document generation cannot continue."""


@dataclass
class AntiChamasData:
    evento: str
    local: str
    logradouro: str
    bairro: str
    cidade: str
    uf: str
    cep: str
    empresa: str
    cnpj: str
    montagem_periodo: str
    evento_periodo: str
    desmontagem_periodo: str
    periodo_resumido: str
    materiais: str
    area_cobertura: str
    produto_utilizado: str
    quantidade_produto: str
    nota_fiscal: str
    numero_certificado: str
    validade: str
    data_emissao: str
    rrt: str
    processo_contru: str = ""
    tratamento_ignifugacao: bool = False
    formulario_rrt_path: str = ""
    assinatura_path: str = ""
    rrt_comprovante_extemporaneo_path: str = ""

    @classmethod
    def from_mapping(cls, values: Mapping[str, object]) -> "AntiChamasData":
        data = {field: str(values.get(field, "") or "").strip() for field in cls.__dataclass_fields__}
        data["tratamento_ignifugacao"] = bool(values.get("tratamento_ignifugacao", False))
        return cls(**data)

    @property
    def endereco_completo(self) -> str:
        """Return the event address in the order used by the anti-flame documents."""
        parts = []
        if self.logradouro:
            parts.append(self.logradouro)
        if self.bairro:
            parts.append(self.bairro)
        text = " - ".join(parts)
        if self.cep:
            text = f"{text}, CEP: {self.cep}" if text else f"CEP: {self.cep}"
        return text


@dataclass
class GeneratedDocument:
    kind: str
    docx_path: str = ""
    pdf_path: str = ""
    warning: str = ""


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value or "").strip())
    cleaned = cleaned.strip("._-")
    return cleaned[:90] or "antichamas"


def month_name_pt(date_text: str) -> tuple[str, str, str]:
    raw = str(date_text or "").strip()
    match = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})", raw)
    if not match:
        now = datetime.now()
        return str(now.day), [
            "Janeiro",
            "Fevereiro",
            "Marco",
            "Abril",
            "Maio",
            "Junho",
            "Julho",
            "Agosto",
            "Setembro",
            "Outubro",
            "Novembro",
            "Dezembro",
        ][now.month - 1], str(now.year)
    day, month, year = match.groups()
    names = [
        "Janeiro",
        "Fevereiro",
        "Marco",
        "Abril",
        "Maio",
        "Junho",
        "Julho",
        "Agosto",
        "Setembro",
        "Outubro",
        "Novembro",
        "Dezembro",
    ]
    year = f"20{year}" if len(year) == 2 else year
    return str(int(day)), names[int(month) - 1], year


def validate_data(
    data: AntiChamasData,
    *,
    require_rrt: bool = True,
    require_signature: bool = True,
) -> list[str]:
    required = {
        "formulario_rrt_path": data.formulario_rrt_path,
        "evento": data.evento,
        "local": data.local,
        "logradouro": data.logradouro,
        "bairro": data.bairro,
        "cep": data.cep,
        "empresa": data.empresa,
        "cnpj": data.cnpj,
        "materiais": data.materiais,
        "area_cobertura": data.area_cobertura,
        "produto_utilizado": data.produto_utilizado,
        "quantidade_produto": data.quantidade_produto,
    }
    if require_signature:
        required["assinatura_path"] = data.assinatura_path
    if require_rrt:
        required["rrt"] = data.rrt
        required["data_emissao"] = data.data_emissao
    return [field for field, value in required.items() if not str(value or "").strip()]


def _fold_text(value: str) -> str:
    value = str(value or "").replace("\u00a0", " ")
    value = value.replace("º", "o").replace("°", "o").replace("²", "2").replace("˛", "2")
    value = unicodedata.normalize("NFD", value)
    value = "".join(ch for ch in value if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", value).strip().lower()


def _extract_labeled_value(text: str, labels: Iterable[str]) -> str:
    raw = str(text or "").replace("\r", "\n")
    lines = [line.strip() for line in raw.splitlines() if line.strip()]
    ordered_labels = sorted(labels, key=len, reverse=True)
    for line in lines:
        folded_line = _fold_text(line)
        for label in ordered_labels:
            folded_label = _fold_text(label).rstrip(" :-.")
            if not folded_line.startswith(folded_label):
                continue
            value = line[len(label) :].strip(" \t:.-")
            if value:
                return value.strip(" .;-")
    for label in ordered_labels:
        pattern = rf"(?is){re.escape(label)}\s*[:\-]\s*(.+?)(?:\n|$)"
        match = re.search(pattern, raw)
        if match:
            value = match.group(1).strip(" .;-")
            if value:
                return value
    return ""


def _extract_regex_value(text: str, patterns: Iterable[str]) -> str:
    raw = str(text or "")
    folded = _fold_text(raw)
    for pattern in patterns:
        match = re.search(pattern, raw, flags=re.IGNORECASE)
        if match:
            value = match.group(1).strip(" .;,-")
            if value:
                return value
        match = re.search(pattern, folded, flags=re.IGNORECASE)
        if match:
            value = match.group(1).strip(" .;,-")
            if value:
                return value
    return ""


def _extract_digit_token_after(text: str, phrases: Iterable[str]) -> str:
    folded = _fold_text(text)
    for phrase in phrases:
        folded_phrase = _fold_text(phrase)
        pattern = rf"{re.escape(folded_phrase)}\D*([0-9][0-9A-Za-z./-]*)"
        match = re.search(pattern, folded, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip(" .;,-")
    return ""


def _event_from_description(description: str) -> str:
    return _extract_labeled_value(
        description,
        [
            "Nome do Evento",
            "Nome do evento",
            "Evento",
        ],
    )


def _split_legacy_event_address(value: str) -> dict[str, str]:
    """Best-effort compatibility parser for the retired single address field."""
    raw = re.sub(r"\s+", " ", str(value or "").replace("\u00a0", " ")).strip(" .;,-")
    if not raw:
        return {}

    result: dict[str, str] = {}
    cep_match = re.search(r"\bCEP\s*[:.-]?\s*(\d{5}-?\d{3})\b", raw, flags=re.IGNORECASE)
    if cep_match:
        result["cep"] = cep_match.group(1)
        raw = (raw[: cep_match.start()] + raw[cep_match.end() :]).strip(" ,;-.")

    parts = [part.strip(" ,;.") for part in re.split(r"\s+-\s+", raw) if part.strip(" ,;.")]
    if len(parts) >= 3:
        # Legacy address layout: logradouro - bairro - cidade/UF, CEP.
        result["logradouro"] = " - ".join(parts[:-2])
        result["bairro"] = parts[-2]
    else:
        result["logradouro"] = raw
    return {key: value for key, value in result.items() if value}


def _fields_from_description(description: str) -> dict[str, str]:
    text = str(description or "")
    fields = {
        "evento": _event_from_description(text),
        "local": _extract_labeled_value(
            text,
            [
                "Nome do local do evento",
                "Local do evento",
                "Local do Evento",
                "Local",
            ],
        ),
        "logradouro": _extract_labeled_value(
            text,
            [
                "Logradouro do Evento",
                "Logradouro do evento",
                "Endereco do Evento",
                "Endereço do Evento",
                "Endere?o do Evento",
                "Endereco do evento",
                "Endereço do evento",
                "Endere?o do evento",
                "Endereco",
                "Endereço",
                "Endere?o",
            ],
        ),
        "bairro": _extract_labeled_value(
            text,
            [
                "Bairro do Evento",
                "Bairro do evento",
                "Bairro",
            ],
        ),
        "cep": _extract_labeled_value(
            text,
            [
                "CEP do Evento",
                "CEP do evento",
                "CEP",
            ],
        ),
        "montagem_periodo": _extract_labeled_value(
            text,
            [
                "Data de inicio e fim da montagem",
                "Data de início e fim da montagem",
                "Montagem do evento",
                "Montagem",
            ],
        ),
        "evento_periodo": _extract_labeled_value(
            text,
            [
                "Data de inicio e fim do evento",
                "Data de início e fim do evento",
                "Realizacao do evento",
                "Realização do evento",
            ],
        ),
        "desmontagem_periodo": _extract_labeled_value(
            text,
            [
                "Data de inicio e fim da desmontagem",
                "Data de início e fim da desmontagem",
                "Desmontagem do evento",
                "Desmontagem",
            ],
        ),
        "area_cobertura": _extract_labeled_value(
            text,
            [
                "Area de cobertura",
                "Área de cobertura",
                "Area cobertura",
                "Área cobertura",
                "Area tratada",
                "Área tratada",
            ],
        ),
        "materiais": _extract_labeled_value(
            text,
            [
                "Materiais",
                "Material a proteger",
            ],
        ),
        "produto_utilizado": _extract_labeled_value(
            text,
            [
                "Produto utilizado",
                "Produto Utilizado",
                "Produto retardante",
            ],
        ),
        "quantidade_produto": _extract_labeled_value(
            text,
            [
                "Quantidade do produto",
                "Quantidade produto",
                "Quantidade",
            ],
        ),
        "nota_fiscal": _extract_labeled_value(
            text,
            [
                "Nota Fiscal Produto",
                "Nota fiscal produto",
                "Nota Fiscal",
                "Nota fiscal",
                "NF",
            ],
        ),
        "numero_certificado": _extract_labeled_value(
            text,
            [
                "Numero certificado",
                "Número certificado",
                "N. certificado",
                "Nº certificado",
                "Certificado",
            ],
        ),
        "validade": _extract_labeled_value(
            text,
            [
                "Validade",
                "Validade do produto",
                "Validade do certificado",
                "Validade antichamas",
            ],
        ),
        "processo_contru": _extract_labeled_value(
            text,
            [
                "Processo CONTRU",
                "Processo Contru",
            ],
        ),
    }
    if not fields["area_cobertura"]:
        area = _extract_regex_value(text, [r"(\d+(?:[,.]\d+)?)\s*m\s*(?:\u00b2|2)\b"])
        if not area:
            match = re.search(r"(\d+(?:[,.]\d+)?)\s*m\s*2\b", _fold_text(text))
            area = match.group(1) if match else ""
        if area:
            fields["area_cobertura"] = f"{area} m²"
    if not fields["nota_fiscal"]:
        fields["nota_fiscal"] = _extract_digit_token_after(text, ["Nota Fiscal Produto", "Nota Fiscal", "NF"])
    if not fields["processo_contru"]:
        fields["processo_contru"] = _extract_digit_token_after(text, ["Processo CONTRU"])
    if fields.get("nota_fiscal"):
        token = _extract_digit_token_after(fields["nota_fiscal"], [""])
        fields["nota_fiscal"] = token or fields["nota_fiscal"]
    if fields.get("processo_contru"):
        token = _extract_digit_token_after(fields["processo_contru"], [""])
        fields["processo_contru"] = token or fields["processo_contru"]
    return {key: value for key, value in fields.items() if str(value or "").strip()}


def load_rrt_common_fields(docx_path: str | Path) -> dict[str, str]:
    """Read a RRT Word form and map common fields into Anti-chamas fields."""
    path = Path(docx_path)
    if not path.is_file():
        raise AntiChamasError(f"Formulario RRT nao encontrado: {path}")
    raw = read_word_form(path)

    def first(*keys: str) -> str:
        for key in keys:
            value = str(raw.get(key, "") or "").strip()
            if value:
                return value
        return ""

    descricao_servico = first("descricao_servico")
    description_fields = _fields_from_description(descricao_servico)
    legacy_address = _split_legacy_event_address(
        first("anti_endereco_evento", "endereco_evento", "endereco_do_evento")
    )
    obra_parts = [
        first("obra_tipo_logradouro"),
        first("obra_logradouro"),
        first("obra_numero"),
    ]
    logradouro = " ".join(part for part in obra_parts if part).strip()
    complemento = first("obra_complemento")
    if complemento:
        logradouro = f"{logradouro} - {complemento}" if logradouro else complemento

    data_inicio = first("data_inicio")
    previsao_termino = first("previsao_termino")
    periodo = " a ".join(part for part in [data_inicio, previsao_termino] if part)

    mapped = {
        "formulario_rrt_path": str(path.resolve()),
        "evento": first("anti_nome_evento", "nome_evento_antichamas", "nome_evento", "nome_do_evento", "evento") or description_fields.get("evento", ""),
        "local": first("anti_local_evento", "nome_local_evento", "local_do_evento", "local_evento") or description_fields.get("local", "") or first("stand_pavilhao", "obra_complemento"),
        "logradouro": first("anti_logradouro_evento", "logradouro_evento", "endereco_evento_logradouro") or description_fields.get("logradouro", "") or legacy_address.get("logradouro", "") or logradouro,
        "bairro": first("anti_bairro_evento", "bairro_evento") or description_fields.get("bairro", "") or legacy_address.get("bairro", "") or first("obra_bairro"),
        "cidade": first("obra_cidade"),
        "uf": first("obra_uf"),
        "cep": first("anti_cep_evento", "cep_evento") or description_fields.get("cep", "") or legacy_address.get("cep", "") or first("obra_cep"),
        "empresa": first("contratante_nome_razao"),
        "cnpj": first("contratante_cnpj"),
        "montagem_periodo": first("anti_montagem_periodo", "montagem_periodo") or description_fields.get("montagem_periodo", "") or data_inicio,
        "evento_periodo": first("anti_evento_periodo", "evento_periodo") or description_fields.get("evento_periodo", "") or periodo,
        "desmontagem_periodo": first("anti_desmontagem_periodo", "desmontagem_periodo") or description_fields.get("desmontagem_periodo", "") or previsao_termino,
        "periodo_resumido": first("anti_periodo_resumido", "periodo_resumido") or description_fields.get("evento_periodo", "") or periodo,
        "materiais": first("anti_materiais", "materiais_antichamas") or description_fields.get("materiais", ""),
        "area_cobertura": first("anti_area_cobertura", "area_cobertura", "area_do_produto") or description_fields.get("area_cobertura", ""),
        "produto_utilizado": first("anti_produto_utilizado", "produto_antichamas", "produto_utilizado") or description_fields.get("produto_utilizado", ""),
        "quantidade_produto": first("anti_quantidade_produto", "quantidade_produto") or description_fields.get("quantidade_produto", ""),
        "nota_fiscal": first("anti_nota_fiscal", "nota_fiscal") or description_fields.get("nota_fiscal", ""),
        "numero_certificado": first("anti_numero_certificado", "numero_certificado", "n_certificado") or description_fields.get("numero_certificado", ""),
        "validade": first("anti_validade", "validade_antichamas", "validade") or description_fields.get("validade", ""),
        "processo_contru": first("anti_processo_contru", "processo_contru") or description_fields.get("processo_contru", ""),
        "rrt": first("numero_rrt", "rrt", "rrt_art"),
    }
    return {key: value for key, value in mapped.items() if value}


def apply_rrt_common_fields(
    values: Mapping[str, object],
    *,
    overwrite: bool = False,
) -> dict[str, object]:
    merged = dict(values)
    form_path = str(merged.get("formulario_rrt_path", "") or "").strip()
    if not form_path:
        return merged
    mapped = load_rrt_common_fields(form_path)
    for key, value in mapped.items():
        if key == "formulario_rrt_path":
            merged[key] = value
        elif overwrite or not str(merged.get(key, "") or "").strip():
            merged[key] = value
    return merged


def _template_path(filename: str) -> Path:
    path = app_antichamas_templates_dir() / filename
    if not path.is_file():
        raise AntiChamasError(f"Modelo anti-chamas nao encontrado: {path}")
    return path


def _set_paragraph_text(
    paragraph,
    text: str,
    *,
    alignment: int | None = None,
    size: float = 10,
    bold: bool | None = None,
) -> None:
    paragraph.clear()
    if alignment is not None:
        paragraph.alignment = alignment
    run = paragraph.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold


def _set_body_paragraph(paragraph, text: str) -> None:
    """Write body text with stable spacing instead of inherited justification."""
    _set_paragraph_text(
        paragraph,
        text,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        size=10,
    )
    paragraph.paragraph_format.space_after = Pt(2)
    paragraph.paragraph_format.line_spacing = 1.0


def _find_paragraph(document: Document, predicate, description: str):
    for paragraph in _iter_paragraphs(document):
        if predicate(paragraph.text.strip()):
            return paragraph
    raise AntiChamasError(f"Modelo anti-chamas incompleto: nao encontrei {description}.")


def _iter_paragraphs(document: Document):
    for paragraph in document.paragraphs:
        yield paragraph
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph


def _style_document(document: Document) -> None:
    try:
        document.styles["Normal"].font.name = "Arial"
        document.styles["Normal"].font.size = Pt(10)
    except Exception:
        pass


def _signature_path(data: AntiChamasData) -> Path | None:
    raw = str(data.assinatura_path or "").strip()
    if not raw:
        return None
    path = Path(raw)
    return path if path.is_file() else None


def _set_signature_paragraph(
    paragraph,
    signature_path: Path | None,
    *,
    width: float = 1.5,
) -> None:
    paragraph.clear()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    if signature_path and signature_path.is_file():
        run = paragraph.add_run()
        run.add_picture(str(signature_path), width=Inches(width))
        return
    run = paragraph.add_run("Assinatura: imagem nao selecionada")
    run.font.name = "Arial"
    run.font.size = Pt(9)


def _add_signature_block(document: Document, signature_path: Path | None) -> None:
    paragraph = document.add_paragraph()
    _set_signature_paragraph(paragraph, signature_path)


def _insert_pdf_signature(page: fitz.Page, signature_path: Path | None, rect: fitz.Rect) -> str:
    if not signature_path or not signature_path.is_file():
        return "Assinatura ausente; documento gerado sem imagem de assinatura."
    try:
        page.insert_image(rect, filename=str(signature_path), keep_proportion=True, overlay=True)
    except Exception as exc:
        return f"Nao foi possivel inserir assinatura: {exc}"
    return ""


def _export_if_possible(docx_path: Path) -> tuple[str, str]:
    pdf_path = docx_path.with_suffix(".pdf")
    generated = export_docx_to_pdf(docx_path, pdf_path)
    if generated and generated.is_file():
        return str(generated), ""
    return "", "DOCX gerado, mas nao consegui exportar PDF. Verifique Microsoft Word ou LibreOffice."


def _copy_doc_template(filename: str, destination: Path) -> Document:
    shutil.copy2(_template_path(filename), destination)
    document = Document(str(destination))
    _style_document(document)
    return document


def _first_number(value: str) -> str:
    text = str(value or "")
    match = re.search(r"\d+(?:[.,]\d+)?", text)
    return match.group(0).replace(".", ",") if match else ""


DEFAULT_ANTICHAMAS_SELECTED_CODES = {
    ("execucao", "2.1.3", 1),
    ("execucao", "2.5.5", 1),
}


def _activity_specs() -> list[dict[str, object]]:
    specs: list[dict[str, object]] = []
    for prefix, title in (("projeto", "Projeto"), ("execucao", "Execucao")):
        for entry in activity_slots(entries_for_prefix(prefix)):
            code = str(entry.get("code", "")).strip()
            if not code:
                continue
            occurrence = int(entry.get("occurrence", 1) or 1)
            key = code_to_key(prefix, code, occurrence)
            label = str(entry.get("label", "")).strip() or f"Atividade {code}"
            max_occurrences = int(entry.get("max_occurrences", 1) or 1)
            occurrence_label = "" if max_occurrences <= 1 else f" - ocorr?ncia {occurrence} de {max_occurrences}"
            specs.append(
                {
                    "prefix": prefix,
                    "title": title,
                    "code": code,
                    "occurrence": occurrence,
                    "max_occurrences": max_occurrences,
                    "key": key,
                    "label": f"{code} - {label}{occurrence_label}",
                    "default_unit": str(entry.get("default_unit", "") or "m?"),
                }
            )
    return specs


def default_antichamas_activity_values(area_cobertura: str = "") -> dict[str, str]:
    quantidade = _first_number(area_cobertura) or str(area_cobertura or "").strip()
    values: dict[str, str] = {
        "projeto": "nao",
        "execucao": "nao",
        "declaracao_acessibilidade": "nao_exigivel",
    }
    selected_by_prefix = {"projeto": 0, "execucao": 0}
    for spec in _activity_specs():
        prefix = str(spec["prefix"])
        code = str(spec["code"])
        occurrence = int(spec["occurrence"] or 1)
        key = str(spec["key"])
        selected = (prefix, code, occurrence) in DEFAULT_ANTICHAMAS_SELECTED_CODES
        values[key] = "sim" if selected else "nao"
        values[f"{key}_quantidade"] = quantidade if selected else ""
        values[f"{key}_unidade"] = str(spec.get("default_unit", "") or "m?") if selected else ""
        if selected:
            selected_by_prefix[prefix] += 1
    values["projeto"] = "sim" if selected_by_prefix["projeto"] else "nao"
    values["execucao"] = "sim" if selected_by_prefix["execucao"] else "nao"
    return values


def _is_yes_activity(value: object) -> bool:
    return str(value or "").strip().lower() in {"sim", "s", "1", "true", "on", "yes"}


def _is_activity_choice_key(key: str, prefix: str) -> bool:
    if key == prefix or not key.startswith(f"{prefix}_"):
        return False
    return not key.endswith(("_quantidade", "_unidade"))


def normalize_antichamas_activity_values(
    area_cobertura: str,
    overrides: Mapping[str, object] | None = None,
) -> dict[str, str]:
    values = default_antichamas_activity_values(area_cobertura)
    if overrides:
        for key, value in overrides.items():
            values[str(key)] = str(value or "").strip()
    for prefix in ("projeto", "execucao"):
        selected = any(_is_activity_choice_key(key, prefix) and _is_yes_activity(value) for key, value in values.items())
        values[prefix] = "sim" if selected else "nao"
    return values


def _append_internal_field(document: Document, label: str, key: str, value: str) -> None:
    table = document.add_table(rows=1, cols=2)
    row = table.rows[0]
    row.cells[0].text = f"{label}\nCampo interno: {key}"
    row.cells[1].text = str(value or "")


def _append_rrt_activity_fields(
    docx_path: Path,
    values: Mapping[str, str],
    *,
    comprovante_extemporaneo: str = "",
) -> None:
    document = Document(str(docx_path))
    document.add_page_break()
    document.add_heading("Campos internos - RRT Anti-chamas", level=2)
    _append_internal_field(document, "Projeto", "projeto", str(values.get("projeto", "nao") or "nao"))
    _append_internal_field(document, "Execucao", "execucao", str(values.get("execucao", "nao") or "nao"))
    _append_internal_field(
        document,
        "Declaracao de acessibilidade",
        "declaracao_acessibilidade",
        str(values.get("declaracao_acessibilidade", "nao_exigivel") or "nao_exigivel"),
    )
    for spec in _activity_specs():
        key = str(spec["key"])
        label = str(spec["label"])
        _append_internal_field(document, label, key, str(values.get(key, "nao") or "nao"))
        _append_internal_field(document, f"{label} - Quantidade", f"{key}_quantidade", str(values.get(f"{key}_quantidade", "") or ""))
        _append_internal_field(document, f"{label} - Unidade", f"{key}_unidade", str(values.get(f"{key}_unidade", "") or ""))
    if str(comprovante_extemporaneo or "").strip():
        _append_internal_field(
            document,
            "Comprovante da RRT extemporanea",
            "arquivo_comprovante_extemporaneo",
            str(comprovante_extemporaneo).strip(),
        )
    document.save(str(docx_path))


def build_antichamas_rrt_description(data: AntiChamasData) -> str:
    lines = [
        f"Nome do Evento: {data.evento}",
        f"Local do evento: {data.local}",
        f"Endereço do Evento: {data.endereco_completo}.",
    ]
    if data.montagem_periodo:
        lines.append(f"Data de início e fim da montagem: {data.montagem_periodo}")
    if data.evento_periodo:
        lines.append(f"Data de início e fim do evento: {data.evento_periodo}")
    if data.desmontagem_periodo:
        lines.append(f"Data de início e fim da desmontagem: {data.desmontagem_periodo}")
    lines.extend(
        [
            "",
            (
                f"Atesto que foi aplicado produto retardante de chamas {data.produto_utilizado}, "
                f"conforme NF nº {data.nota_fiscal or 'a informar'}, aplicado conforme rendimento técnico do fabricante, "
                f"nos materiais cenográficos compostos por {data.materiais}, com área tratada de {data.area_cobertura}, "
                "dispostos na cenografia do evento."
            ),
            "",
            (
                "A aplicação foi realizada conforme especificações técnicas do fabricante, garantindo melhoria no "
                "comportamento ao fogo e classificação do material conforme ensaios e documentação técnica do produto, "
                "observando a IT-10 do Corpo de Bombeiros e normas técnicas pertinentes."
            ),
            "",
            (
                "Atesto ainda que as áreas tratadas possuem validade conforme especificação do fabricante durante o "
                "período do evento, desde que mantidas as condições adequadas de uso, montagem e conservação."
            ),
            "",
            f"Nota Fiscal Produto: {data.nota_fiscal or 'a informar'}.",
        ]
    )
    if data.processo_contru:
        lines.append(f"Processo CONTRU Nº {data.processo_contru}.")
    return "\n".join(lines).strip()


def generate_rrt_antichamas_form(
    data: AntiChamasData,
    output_dir: Path,
    timestamp: str,
    *,
    add_to_batch: bool = False,
    activity_overrides: Mapping[str, object] | None = None,
) -> GeneratedDocument:
    source_path = Path(data.formulario_rrt_path)
    raw = read_word_form(source_path)
    source_description = str(raw.get("descricao_servico", "") or "").strip()
    values = dict(raw)
    values.update(
        {
            "tipo_rrt": "simples",
            "forma_participacao": "INDIVIDUAL",
            "tipologia": "Não se aplica",
            "descricao_servico": source_description or build_antichamas_rrt_description(data),
            "ponto_aereo": "nao",
            "valor_honorarios": values.get("valor_honorarios") or "130,68",
            "justificativa_valor": "",
        }
    )
    created, archived = create_formulario(
        "simples",
        values,
        input_dir=output_dir,
        history_dir=app_created_forms_history_dir(),
        timestamp=f"antichamas_{safe_filename(data.evento)}_{timestamp}",
    )
    activity_values = normalize_antichamas_activity_values(data.area_cobertura, activity_overrides)
    _append_rrt_activity_fields(
        created,
        activity_values,
        comprovante_extemporaneo=data.rrt_comprovante_extemporaneo_path,
    )
    shutil.copy2(created, archived)
    if add_to_batch:
        add_sources(app_input_dir(), [created], source_kind="antichamas")
        warning = "Formulario RRT Anti-chamas criado e adicionado ao lote da Automacao RRT."
    else:
        warning = "Formulario RRT Anti-chamas temporario criado para emissao direta."
    return GeneratedDocument("Formulario RRT Anti-chamas", str(created), "", warning)


def extract_rrt_number_from_text(text: str) -> str:
    raw = str(text or "")
    patterns = [
        r"\bRRT\s*N\D{0,12}(\d{6,})\b",
        r"\bRRT\s*N[ºo°]?\s*[:\-]?\s*(\d{6,})\b",
        r"\bRRT\b[^\d]{0,24}(\d{6,})\b",
        r"\bRRT\s+(\d{6,})\b",
        r"\bN[ºo°]\s*(?:DA\s*)?RRT\s*[:\-]?\s*(\d{6,})\b",
    ]
    for pattern in patterns:
        match = re.search(pattern, raw, flags=re.IGNORECASE)
        if match:
            return match.group(1).strip()
    return ""


def extract_rrt_number_from_pdf(path: str | Path) -> str:
    pdf_path = Path(path)
    if not pdf_path.is_file() or pdf_path.suffix.lower() != ".pdf":
        return ""
    try:
        doc = fitz.open(str(pdf_path))
        try:
            text = "\n".join(page.get_text("text") for page in doc)
        finally:
            doc.close()
    except Exception:
        return ""
    return extract_rrt_number_from_text(text)


def _rrt_number_from_emission_result(result: Mapping[str, object]) -> str:
    items = result.get("itens", [])
    if not isinstance(items, list):
        return ""
    for item in items:
        if not isinstance(item, Mapping):
            continue
        numero = str(item.get("numero_rrt", "") or "").strip()
        if numero:
            return numero
        for key in ("boleto_pdf", "pdf_central", "pdf_pasta_cliente"):
            numero = extract_rrt_number_from_pdf(str(item.get(key, "") or ""))
            if numero:
                return numero
    return ""


def emit_antichamas_rrt(
    data: AntiChamasData,
    output_dir: Path,
    timestamp: str,
    *,
    cau_login: str,
    cau_password: str,
    visivel: bool = False,
    timeout: int = 20,
    activity_overrides: Mapping[str, object] | None = None,
) -> tuple[GeneratedDocument, dict[str, object], str]:
    if not str(cau_login or "").strip() or not str(cau_password or ""):
        raise AntiChamasError("Login e senha do SICCAU sao obrigatorios para emitir a RRT Anti-chamas.")
    issues = runtime_integrity_issues(require_worker=False, require_browser=True)
    if issues:
        raise AntiChamasError("Pacote incompleto para emitir RRT:\n" + "\n".join(f"- {item}" for item in issues))
    browser_dir = app_browser_dir()
    if browser_dir.exists():
        os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(browser_dir)

    rrt_doc = generate_rrt_antichamas_form(
        data,
        output_dir,
        timestamp,
        add_to_batch=False,
        activity_overrides=activity_overrides,
    )
    form_path = Path(rrt_doc.docx_path)

    from converter_lote_formularios import converter_um, identificar_tipo
    from executar_lote_formularios import executar_txt
    import automacao_rrt_cau_definitiva as rrt
    from atualizar_txt_por_word import read_word_form as read_form_values

    valores = read_form_values(form_path)
    tipo = identificar_tipo(form_path, valores)
    convertido = converter_um(form_path, tipo, 1, valores, batch_item=None)
    convertido.formulario_id = f"antichamas_{timestamp}"
    convertido.original_path = str(form_path.resolve())
    convertido.original_stem = form_path.stem
    convertido.internal_filename = form_path.name
    convertido.source_kind = "antichamas_direct"

    with rrt.sync_playwright() as pw:
        result = executar_txt(
            pw,
            convertido,
            str(cau_login).strip(),
            str(cau_password),
            int(timeout),
            oculto=not visivel,
            fluxo_filtro="execucao",
            activity_overrides=None,
        )

    numero_rrt = _rrt_number_from_emission_result(result)
    if not numero_rrt:
        failed_messages = []
        items = result.get("itens", [])
        if isinstance(items, list):
            for item in items:
                if not isinstance(item, Mapping) or item.get("sucesso"):
                    continue
                message = str(item.get("mensagem", "") or "").strip()
                if message:
                    failed_messages.append(message)
        if failed_messages:
            raise AntiChamasError(
                "A RRT Anti-chamas nao chegou ao boleto. Motivo informado pelo SICCAU: "
                f"{failed_messages[0]} Confira a saida: {result.get('saida', '')}"
            )
        raise AntiChamasError(
            "A RRT Anti-chamas foi processada, mas nao consegui capturar o numero da RRT no resultado/boleto. "
            f"Confira a saida: {result.get('saida', '')}"
        )
    result["numero_rrt_capturado"] = numero_rrt
    rrt_doc.warning = f"RRT Anti-chamas emitida. Numero capturado: {numero_rrt}."
    return rrt_doc, dict(result), numero_rrt


def generate_atestado_ignifugacao(data: AntiChamasData, output_dir: Path) -> GeneratedDocument:
    docx_path = output_dir / f"{safe_filename(data.evento)}__atestado_ignifugacao.docx"
    document = _copy_doc_template(TEMPLATE_IGNIFUGACAO, docx_path)
    day, month, year = month_name_pt(data.data_emissao)
    signature_path = _signature_path(data)
    material_line = (
        f"{data.materiais}, dispostos na cenografia do evento, considerando {data.area_cobertura} "
        f"com o produto retardante de chamas {data.produto_utilizado}, conforme NF n. {data.nota_fiscal or 'nao informada'} "
        "aplicado conforme rendimento tecnico do fabricante"
    )
    paragraphs = list(_iter_paragraphs(document))
    for paragraph in paragraphs:
        text = paragraph.text.strip()
        folded_text = _fold_text(text)
        if text.startswith("Local:"):
            _set_paragraph_text(paragraph, f"Local:\t {data.local}")
        elif text.startswith("Logradouro:"):
            _set_paragraph_text(paragraph, f"Logradouro: {data.logradouro}")
        elif text.startswith("Bairro:"):
            bairro = " - ".join(part for part in [data.bairro, data.cidade, data.uf] if part)
            _set_paragraph_text(paragraph, f"Bairro: {bairro}")
        elif text.startswith("Munic"):
            _set_paragraph_text(paragraph, f"Municipio/UF/CEP: {data.cidade}/{data.uf} - {data.cep}")
        elif folded_text.startswith("responsavel montagem"):
            _set_paragraph_text(paragraph, f"Responsavel montagem: {data.empresa}")
        elif text.startswith("CNPJ:"):
            _set_paragraph_text(paragraph, f"CNPJ:  {data.cnpj}")
        elif text.startswith("Evento:"):
            _set_paragraph_text(paragraph, f"Evento: {data.evento}")
        elif text.startswith("Montagem do evento:"):
            _set_paragraph_text(paragraph, f"Montagem do evento: {data.montagem_periodo}")
        elif text.startswith("Realiza"):
            _set_paragraph_text(paragraph, f"Realizacao do evento: {data.evento_periodo}")
        elif text.startswith("Desmontagem do evento:"):
            _set_paragraph_text(paragraph, f"Desmontagem do evento: {data.desmontagem_periodo}")
        elif "produto retardante de chamas" in text or text.lower().startswith(("tecidos", "tecido")):
            _set_body_paragraph(paragraph, material_line)
        elif text.startswith("Atesto ainda"):
            _set_body_paragraph(
                paragraph,
                "Atesto ainda que as areas tratadas possuem validade "
                f"{data.validade or 'conforme especificacao do fabricante'}, "
                "desde que mantidas as condicoes adequadas de uso, montagem e conservacao.",
            )
        elif text.startswith("S"):
            if "Paulo" in text and any(ch.isdigit() for ch in text):
                _set_paragraph_text(
                    paragraph,
                    f"Sao Paulo, {day} de {month} de {year}",
                    alignment=WD_ALIGN_PARAGRAPH.RIGHT,
                )
        elif "Assinatura Digital" in text:
            _set_signature_paragraph(paragraph, signature_path)
        elif "RRT:" in text:
            _set_paragraph_text(
                paragraph,
                f"Arquiteto e Urbanista / Engenheiro de Seguranca do Trabalho - {PROFESSIONAL_REGISTRATION} - RRT: {data.rrt}",
                alignment=WD_ALIGN_PARAGRAPH.CENTER,
                size=9,
            )
    document.save(str(docx_path))
    pdf_path, warning = _export_if_possible(docx_path)
    return GeneratedDocument("Atestado de Ignifugacao", str(docx_path), pdf_path, warning)


def generate_anexo_q(data: AntiChamasData, output_dir: Path) -> GeneratedDocument:
    docx_path = output_dir / f"{safe_filename(data.evento)}__anexo_q_cmar.docx"
    day, month, year = month_name_pt(data.data_emissao)
    signature_path = _signature_path(data)
    document = _copy_doc_template(TEMPLATE_ANEXO_Q, docx_path)
    if not document.tables:
        raise AntiChamasError("Modelo Anexo Q/CMAR nao possui a tabela de conteudo esperada.")

    table = document.tables[0]
    body_cell = table.cell(2, 0)
    statement = next((p for p in body_cell.paragraphs if p.text.strip().startswith("Eu,")), None)
    if statement is None:
        raise AntiChamasError("Modelo Anexo Q/CMAR nao possui o texto principal esperado.")
    _set_paragraph_text(
        statement,
        f"Eu, {PROFESSIONAL_NAME}, responsavel tecnico, registrado sob o n. "
        f"{PROFESSIONAL_REGISTRATION}, atesto para os devidos fins que os materiais de acabamento e revestimento {data.materiais}, "
        f"usados no evento {data.evento}, a ser realizado em {data.local}, sito a {data.endereco_completo}, "
        "atenderam aos parametros tecnicos do Decreto Estadual n. 63.911/18 e IT 10/18, "
        f"devido atestado atraves da ART/RRT n. {data.rrt}.",
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        size=10,
    )
    statement.paragraph_format.space_after = Pt(6)

    body_paragraphs = body_cell.paragraphs
    if data.processo_contru and len(body_paragraphs) > 5:
        _set_paragraph_text(body_paragraphs[5], f"Processo CONTRU n. {data.processo_contru}.")
    date_paragraph = next((p for p in body_paragraphs if p.text.strip().startswith("S")), None)
    if date_paragraph is None:
        raise AntiChamasError("Modelo Anexo Q/CMAR nao possui o campo de data esperado.")
    _set_paragraph_text(
        date_paragraph,
        f"Sao Paulo, {day} de {month} de {year}.",
        alignment=WD_ALIGN_PARAGRAPH.RIGHT,
    )

    for paragraph in body_paragraphs:
        text = paragraph.text.strip()
        if text.startswith("Observ"):
            _set_paragraph_text(paragraph, "Observacoes:", bold=True, size=8.5)
        elif text.startswith("Anexar ART"):
            _set_paragraph_text(
                paragraph,
                "1) Anexar ART/RRT descrevendo a responsabilidade tecnica de aplicacao de materiais de "
                "acabamento e revestimento conforme decreto estadual e IT 10.",
                alignment=WD_ALIGN_PARAGRAPH.LEFT,
                size=8.5,
            )
        elif text.startswith("2)"):
            _set_paragraph_text(
                paragraph,
                "2) A manutencao dos materiais de acabamento e revestimento fica sob responsabilidade do "
                "usuario ou responsavel pelo uso da edificacao.",
                alignment=WD_ALIGN_PARAGRAPH.LEFT,
                size=8.5,
            )

    signature_cell = table.cell(3, 0)
    signature_slot = signature_cell.paragraphs[1] if len(signature_cell.paragraphs) > 1 else signature_cell.paragraphs[0]
    _set_signature_paragraph(signature_slot, signature_path, width=1.25)
    owner_cell = table.cell(3, 2)
    for paragraph in owner_cell.paragraphs:
        text = paragraph.text.strip()
        if text.startswith("Propriet"):
            _set_paragraph_text(
                paragraph,
                f"Proprietario/Resp. pelo uso: {data.empresa}",
                alignment=WD_ALIGN_PARAGRAPH.CENTER,
                size=7.5,
            )
        elif text.startswith("RG"):
            _set_paragraph_text(
                paragraph,
                f"CNPJ: {data.cnpj}",
                alignment=WD_ALIGN_PARAGRAPH.CENTER,
                size=8,
            )
    document.save(str(docx_path))
    pdf_path, warning = _export_if_possible(docx_path)
    return GeneratedDocument("Anexo Q CMAR", str(docx_path), pdf_path, warning)


def generate_atestado_materiais(data: AntiChamasData, output_dir: Path) -> GeneratedDocument:
    docx_path = output_dir / f"{safe_filename(data.evento)}__atestado_materiais_acabamento.docx"
    day, month, year = month_name_pt(data.data_emissao)
    signature_path = _signature_path(data)
    document = _copy_doc_template(TEMPLATE_MATERIAIS, docx_path)
    periodo = data.periodo_resumido or data.evento_periodo
    statement = _find_paragraph(document, lambda text: text.startswith("Eu,"), "texto principal do atestado de materiais")
    _set_paragraph_text(
        statement,
        f"Eu, {PROFESSIONAL_NAME}, registrado sob o n. {PROFESSIONAL_REGISTRATION}, ATESTO "
        "para fins de comprovacao das condicoes de seguranca e sob as penas da Lei, que os materiais de "
        f"acabamento e revestimento {data.materiais} utilizados no evento {data.evento}, a ser realizado em "
        f"{data.local}, sito a {data.endereco_completo}, no periodo de {periodo}:",
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        size=10,
    )
    statement.paragraph_format.space_after = Pt(6)
    option_one = _find_paragraph(document, lambda text: text.startswith("[") and "nao apresentam" in _fold_text(text), "primeira declaracao de materiais")
    option_two = _find_paragraph(document, lambda text: text.startswith("[") and "receberam" in text, "segunda declaracao de materiais")
    if data.tratamento_ignifugacao:
        _set_body_paragraph(option_one, "[  ] nao apresentam, segundo fabricante, padroes de emissao de gases e carga incendio que necessitem tratamento especial para diminuicao da velocidade de propagacao de chamas.")
        _set_body_paragraph(option_two, "[X] receberam o devido tratamento de ignifugacao, que restringe a propagacao de fogo e o desenvolvimento de fumaca, atendendo aos parametros tecnicos estabelecidos na Instrucao Tecnica n. 10, integrante ao Decreto Estadual n. 63.911/2018, e normas tecnicas pertinentes.")
    else:
        _set_body_paragraph(option_one, "[X] nao apresentam, segundo fabricante, padroes de emissao de gases e carga incendio que necessitem tratamento especial para diminuicao da velocidade de propagacao de chamas.")
        _set_body_paragraph(option_two, "[  ] receberam o devido tratamento de ignifugacao, que restringe a propagacao de fogo e o desenvolvimento de fumaca, atendendo aos parametros tecnicos estabelecidos na Instrucao Tecnica n. 10, integrante ao Decreto Estadual n. 63.911/2018, e normas tecnicas pertinentes.")
    date_paragraph = _find_paragraph(document, lambda text: text.startswith("S") and "Paulo" in text, "campo de data do atestado de materiais")
    _set_paragraph_text(
        date_paragraph,
        f"Sao Paulo, {day} de {month} de {year}",
        alignment=WD_ALIGN_PARAGRAPH.RIGHT,
    )
    signature_paragraph = _find_paragraph(document, lambda text: "Assinatura Digital" in text, "campo de assinatura do atestado de materiais")
    _set_signature_paragraph(signature_paragraph, signature_path, width=1.35)
    rrt_paragraph = _find_paragraph(document, lambda text: text.startswith("ART/RRT:"), "campo ART/RRT do atestado de materiais")
    _set_paragraph_text(
        rrt_paragraph,
        f"ART/RRT: {data.rrt}",
        alignment=WD_ALIGN_PARAGRAPH.CENTER,
        size=10,
    )
    document.save(str(docx_path))
    pdf_path, warning = _export_if_possible(docx_path)
    return GeneratedDocument("Atestado de Materiais e Acabamento", str(docx_path), pdf_path, warning)


def _insert_textbox(page, rect: tuple[float, float, float, float], text: str, *, size: float = 11, align: int = fitz.TEXT_ALIGN_LEFT) -> None:
    font_kwargs = _pdf_font_kwargs()
    page.insert_textbox(
        fitz.Rect(*rect),
        _pdf_safe_text(text),
        fontsize=size,
        **font_kwargs,
        color=(0, 0, 0),
        align=align,
    )


def _pdf_font_kwargs() -> dict[str, str]:
    for font_path in [
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "arial.ttf",
        Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "ARIAL.TTF",
    ]:
        if font_path.is_file():
            return {"fontname": "Arial", "fontfile": str(font_path)}
    return {"fontname": "helv"}


def _pdf_safe_text(text: str) -> str:
    value = _compact_pdf_text(text)
    value = value.replace("º", "o").replace("°", "o").replace("²", "2")
    normalized = unicodedata.normalize("NFD", value)
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")


def _insert_text(page, point: tuple[float, float], text: str, *, size: float = 11) -> None:
    font_kwargs = _pdf_font_kwargs()
    page.insert_text(
        fitz.Point(*point),
        _pdf_safe_text(text),
        fontsize=size,
        **font_kwargs,
        color=(0, 0, 0),
    )


def _compact_pdf_text(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "").replace("\u00a0", " ")).strip()


def _insert_single_line_fit(
    page,
    point: tuple[float, float],
    text: str,
    *,
    max_width: float,
    max_size: float = 9,
    min_size: float = 5.5,
) -> None:
    value = _pdf_safe_text(text)
    if not value:
        return
    size = max_size
    while size > min_size and fitz.get_text_length(value, fontname="helv", fontsize=size) > max_width:
        size -= 0.25
    if fitz.get_text_length(value, fontname="helv", fontsize=size) > max_width:
        while value and fitz.get_text_length(value + "...", fontname="helv", fontsize=size) > max_width:
            value = value[:-1].rstrip()
        value = value + "..." if value else ""
    if value:
        _insert_text(page, point, value, size=size)


def _insert_certificate_value(
    page,
    rect: tuple[float, float, float, float],
    text: str,
    *,
    size: float = 11,
) -> None:
    _insert_textbox(page, rect, text, size=size)


def _insert_certificate_line(
    page: fitz.Page,
    y: float,
    text: str,
    *,
    max_width: float = 430,
    max_size: float = 10,
) -> None:
    """Place a certificate value after the longest printed label column."""
    _insert_single_line_fit(page, (270, y), text, max_width=max_width, max_size=max_size)


def generate_certificado(data: AntiChamasData, output_dir: Path) -> GeneratedDocument:
    output_path = output_dir / f"{safe_filename(data.evento)}__certificado_antichamas.pdf"
    doc = fitz.open(str(_template_path(TEMPLATE_CERTIFICADO)))
    warning = ""
    try:
        page = doc[0]
        # The labels have different widths. A fixed value column prevents text
        # from landing over a label when a material or product name is long.
        _insert_certificate_line(page, 306, data.evento)
        _insert_certificate_line(page, 323, data.local)
        _insert_certificate_line(page, 340, data.endereco_completo or data.logradouro, max_size=8.5)
        _insert_certificate_line(page, 357, data.empresa, max_size=8.5)
        _insert_certificate_line(page, 374, data.materiais, max_size=8.5)
        _insert_certificate_line(page, 391, data.area_cobertura)
        _insert_certificate_line(page, 408, data.produto_utilizado, max_width=260, max_size=8.5)
        _insert_certificate_line(page, 425, data.quantidade_produto, max_width=260)
        cert_number = data.numero_certificado or (f"NF: {data.nota_fiscal}" if data.nota_fiscal else "")
        _insert_single_line_fit(page, (205, 470), cert_number, max_width=315, max_size=9)
        _insert_single_line_fit(page, (205, 487), data.validade, max_width=315, max_size=9)
        _insert_single_line_fit(page, (205, 504), data.data_emissao, max_width=315, max_size=9)
        warning = _insert_pdf_signature(page, _signature_path(data), fitz.Rect(560, 404, 712, 456))
        doc.save(str(output_path))
    finally:
        doc.close()
    return GeneratedDocument("Certificado Antichamas", "", str(output_path), warning)


def generate_antichamas_documents(
    values: Mapping[str, object],
    output_dir: str | Path | None = None,
    *,
    selected: Iterable[str] | None = None,
    cau_login: str = "",
    cau_password: str = "",
    rrt_visivel: bool = False,
    rrt_timeout: int = 20,
) -> dict[str, object]:
    values = apply_rrt_common_fields(values)
    data = AntiChamasData.from_mapping(values)
    activity_overrides = values.get("activity_overrides") if isinstance(values, Mapping) else None
    if not isinstance(activity_overrides, Mapping):
        activity_overrides = None
    selected_set = set(selected) if selected is not None else {"ignifugacao", "anexo_q", "certificado", "materiais"}
    document_keys = {"ignifugacao", "anexo_q", "certificado", "materiais"}
    will_emit_rrt = "rrt_antichamas" in selected_set
    missing = validate_data(
        data,
        require_rrt=bool(selected_set & document_keys) and not will_emit_rrt,
        require_signature=bool(selected_set & document_keys),
    )
    if missing:
        raise AntiChamasError("Campos obrigatorios ausentes: " + ", ".join(missing))
    if not Path(data.formulario_rrt_path).is_file():
        raise AntiChamasError(f"Formulario RRT nao encontrado: {data.formulario_rrt_path}")
    if (selected_set & document_keys) and not Path(data.assinatura_path).is_file():
        raise AntiChamasError(f"Imagem de assinatura nao encontrada: {data.assinatura_path}")
    base_output = Path(output_dir).resolve() if output_dir else app_antichamas_output_dir()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    folder = base_output / f"antichamas_{safe_filename(data.evento)}_{timestamp}"
    folder.mkdir(parents=True, exist_ok=True)

    documents: list[GeneratedDocument] = []
    emission_result: dict[str, object] = {}
    if will_emit_rrt:
        rrt_doc, emission_result, numero_rrt = emit_antichamas_rrt(
            data,
            folder,
            timestamp,
            cau_login=cau_login,
            cau_password=cau_password,
            visivel=rrt_visivel,
            timeout=rrt_timeout,
            activity_overrides=activity_overrides,
        )
        data.rrt = numero_rrt
        documents.append(rrt_doc)
    if "ignifugacao" in selected_set:
        documents.append(generate_atestado_ignifugacao(data, folder))
    if "anexo_q" in selected_set:
        documents.append(generate_anexo_q(data, folder))
    if "certificado" in selected_set:
        documents.append(generate_certificado(data, folder))
    if "materiais" in selected_set:
        documents.append(generate_atestado_materiais(data, folder))

    summary = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "output_dir": str(folder),
        "data": asdict(data),
        "rrt_emission": emission_result,
        "documents": [asdict(item) for item in documents],
    }
    (folder / "resumo_antichamas.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary
