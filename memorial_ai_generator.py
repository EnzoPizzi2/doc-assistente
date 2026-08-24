# -*- coding: utf-8 -*-
"""Generate a company-style mezzanine memo from PDF attachments with OpenAI."""
from __future__ import annotations

import base64
import io
import json
import os
import re
import shutil
import subprocess
import time
import unicodedata
import urllib.error
import urllib.request
import warnings
from datetime import datetime
from pathlib import Path
from typing import Iterable, Mapping

import fitz
from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Pt


RESPONSES_URL = "https://api.openai.com/v1/responses"
FILES_URL = "https://api.openai.com/v1/files"
DEFAULT_MODEL = (
    os.environ.get("DOC_RRT_MEMORIAL_MODEL")
    or os.environ.get("DOC_RRT_OPENAI_MODEL")
    or os.environ.get("OPENAI_MODEL")
    or "gpt-5"
)
MAX_PDF_BYTES = 50 * 1024 * 1024
PROMPT_FILENAME = "prompt_memorial_mezanino_empresa.md"
CALCULO_PROMPT_FILENAME = "prompt_memorial_calculo_empresa.md"
LETTERHEAD_FILENAME = "DOC-TIMBRADO-W.docx"
REFERENCE_DIRNAME = "memorial_calculo_referencias"
PDF_MIME = "application/pdf"
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
OPENAI_RETRY_ATTEMPTS = 3
MAX_PROJECT_VISUAL_PAGES = 24
PROJECT_VISUAL_DPI = 150
IMAGE_MARKER_RE = re.compile(
    r"^\s*\[\[\s*IMAGEM_PROJETO_PAGINA\s*:\s*(\d+)\s*(?:\|\s*(.+?))?\s*\]\]\s*$",
    re.IGNORECASE,
)
LEGACY_FIGURE_MARKER_RE = re.compile(
    r"^\s*\[INSERIR\s+(?:FIGURA|IMAGEM)[^\]]*\]\s*$",
    re.IGNORECASE,
)
BULLET_PREFIX_RE = re.compile(r"^\s*(?:[-*•]\s+|\d+[\.)]\s+)")
DEDUPE_RECENT_WINDOW = 10
DEDUPE_MIN_RECENT_CHARS = 10


class MemorialAiError(RuntimeError):
    """Raised when the AI-backed memo flow cannot continue safely."""


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value or "").strip())
    cleaned = cleaned.strip("._-")
    return cleaned[:80] or "memorial_mezanino"


def _source_dir() -> Path:
    return Path(__file__).resolve().parent


def _prompt_candidates(filename: str = PROMPT_FILENAME) -> list[Path]:
    return [
        _source_dir() / filename,
        _source_dir() / "Sistema" / filename,
        _source_dir().parent / filename,
    ]


def _letterhead_candidates() -> list[Path]:
    return [
        _source_dir() / LETTERHEAD_FILENAME,
        _source_dir() / "Sistema" / LETTERHEAD_FILENAME,
        _source_dir().parent / LETTERHEAD_FILENAME,
    ]


def _reference_dir_candidates() -> list[Path]:
    return [
        _source_dir() / REFERENCE_DIRNAME,
        _source_dir() / "Sistema" / REFERENCE_DIRNAME,
        _source_dir().parent / REFERENCE_DIRNAME,
    ]


def _reference_dir() -> Path | None:
    for path in _reference_dir_candidates():
        if path.is_dir():
            return path
    return None


def load_company_prompt(filename: str = PROMPT_FILENAME) -> str:
    for path in _prompt_candidates(filename):
        if path.is_file():
            return path.read_text(encoding="utf-8").strip()
    raise MemorialAiError(f"Prompt interno nao encontrado: {filename}")


def load_letterhead_docx_path() -> Path | None:
    for path in _letterhead_candidates():
        if path.is_file():
            return path
    return None


def validate_pdf(path: str | Path, label: str) -> Path:
    pdf_path = Path(path).resolve()
    if not pdf_path.is_file():
        raise MemorialAiError(f"{label}: PDF nao encontrado.")
    if pdf_path.suffix.lower() != ".pdf":
        raise MemorialAiError(f"{label}: selecione um arquivo PDF.")
    size = pdf_path.stat().st_size
    if size <= 0:
        raise MemorialAiError(f"{label}: PDF vazio.")
    if size > MAX_PDF_BYTES:
        raise MemorialAiError(f"{label}: PDF acima de 50 MB.")
    return pdf_path


def validate_docx(path: str | Path, label: str) -> Path:
    docx_path = Path(path).resolve()
    if not docx_path.is_file():
        raise MemorialAiError(f"{label}: DOCX nao encontrado.")
    if docx_path.suffix.lower() != ".docx":
        raise MemorialAiError(f"{label}: selecione um arquivo DOCX.")
    size = docx_path.stat().st_size
    if size <= 0:
        raise MemorialAiError(f"{label}: DOCX vazio.")
    if size > MAX_PDF_BYTES:
        raise MemorialAiError(f"{label}: DOCX acima de 50 MB.")
    return docx_path


def validate_pdf_attachments(
    project_pdf: str | Path,
    manual_pdf: str | Path | None,
    supplemental_pdf: str | Path | None = None,
    *,
    manual_required: bool = True,
) -> tuple[Path, Path | None, Path | None]:
    project = validate_pdf(project_pdf, "Projeto tecnico/3D")
    manual: Path | None = None
    if str(manual_pdf or "").strip():
        manual = validate_pdf(str(manual_pdf), "Manual do expositor/local")
    elif manual_required:
        raise MemorialAiError("Manual do expositor/local: PDF nao encontrado.")
    supplemental: Path | None = None
    if str(supplemental_pdf or "").strip():
        supplemental = validate_pdf(supplemental_pdf, "Descritivo/dados complementares")
    total = project.stat().st_size
    if manual:
        total += manual.stat().st_size
    if supplemental:
        total += supplemental.stat().st_size
    if total > MAX_PDF_BYTES:
        raise MemorialAiError("A soma dos PDFs passa de 50 MB. Reduza ou divida os arquivos antes de enviar.")
    return project, manual, supplemental


def validate_pdf_pair(project_pdf: str | Path, manual_pdf: str | Path) -> tuple[Path, Path]:
    project, manual, _ = validate_pdf_attachments(project_pdf, manual_pdf)
    if manual is None:
        raise MemorialAiError("Manual do expositor/local: PDF nao encontrado.")
    return project, manual


def _file_to_data_url(path: Path, mime_type: str) -> str:
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime_type};base64,{encoded}"


def _pdf_to_data_url(path: Path) -> str:
    return _file_to_data_url(path, PDF_MIME)


def _compact_cell_value(value: object, limit: int = 120) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r", " ").replace("\n", " / ").strip()
    return text[:limit]


def _summarize_workbook(path: Path, *, max_rows: int = 16, max_cols: int = 12) -> str:
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            wb = load_workbook(path, data_only=False, keep_vba=path.suffix.lower() == ".xlsm")
    except Exception as exc:
        return f"Arquivo {path.name}: nao foi possivel ler a planilha ({exc})."
    parts: list[str] = [f"Arquivo: {path.name}", f"Abas: {', '.join(wb.sheetnames)}"]
    for ws in wb.worksheets:
        parts.append(f"Aba {ws.title}: {ws.max_row} linhas x {ws.max_column} colunas")
        shown = 0
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_rows), min_col=1, max_col=min(ws.max_column, max_cols)):
            values = [_compact_cell_value(cell.value) for cell in row]
            if any(values):
                parts.append("  " + " | ".join(values))
                shown += 1
            if shown >= 8:
                break
        formulas: list[str] = []
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas.append(f"{cell.coordinate}={_compact_cell_value(cell.value, 80)}")
                    if len(formulas) >= 6:
                        break
            if len(formulas) >= 6:
                break
        if formulas:
            parts.append("  formulas principais: " + "; ".join(formulas))
    return "\n".join(parts)


def _summarize_pdf(path: Path, *, max_pages: int = 3) -> str:
    try:
        doc = fitz.open(str(path))
    except Exception as exc:
        return f"Arquivo {path.name}: nao foi possivel ler o PDF ({exc})."
    parts = [f"Arquivo: {path.name}", f"Paginas: {doc.page_count}"]
    for index in range(min(doc.page_count, max_pages)):
        text = doc.load_page(index).get_text("text").strip().replace("\r", " ").replace("\n", " | ")
        if text:
            parts.append(f"Pagina {index + 1}: {text[:900]}")
    return "\n".join(parts)


def build_memorial_reference_context() -> str:
    """Return a compact textual context for the two company rigging memorial models."""
    folder = _reference_dir()
    if not folder:
        return "Referencias internas de memorial de calculo nao encontradas no pacote."
    ordered = [
        ("MODELO_GL_1_A_4_ESTRUTURAS - modelo vazio", "modelo_gl_1_a_4_estruturas.xlsm"),
        ("MODELO_GL_1_A_4_ESTRUTURAS - exemplo preenchido Lacerda", "exemplo_gl_1_a_4_lacerda.xlsm"),
        ("MODELO_GL_1_A_4_ESTRUTURAS - projeto exemplo Lacerda", "exemplo_gl_1_a_4_lacerda_projeto.pdf"),
        ("MODELO_2025_ESTRUTURA_AEREA - modelo vazio", "modelo_2025_estrutura_aerea.xlsx"),
        ("MODELO_2025_ESTRUTURA_AEREA - exemplo preenchido Socesp Astrazeneca", "exemplo_2025_socesp_astrazeneca.xlsx"),
        ("MODELO_2025_ESTRUTURA_AEREA - projeto exemplo Socesp Astrazeneca", "exemplo_2025_socesp_astrazeneca_projeto.pdf"),
    ]
    sections: list[str] = []
    for title, filename in ordered:
        path = folder / filename
        if not path.is_file():
            sections.append(f"## {title}\nArquivo ausente: {filename}")
            continue
        if path.suffix.lower() in {".xlsx", ".xlsm"}:
            summary = _summarize_workbook(path)
        elif path.suffix.lower() == ".pdf":
            summary = _summarize_pdf(path)
        else:
            summary = f"Arquivo disponivel: {path.name}"
        sections.append(f"## {title}\n{summary}")
    return "\n\n".join(sections)


def _openai_error_message(raw: str) -> str:
    message = raw
    try:
        error_payload = json.loads(raw)
        if isinstance(error_payload, Mapping):
            error = error_payload.get("error")
            if isinstance(error, Mapping) and error.get("message"):
                message = str(error.get("message"))
    except Exception:
        pass
    return message


def _is_retryable_error(exc: BaseException) -> bool:
    if isinstance(exc, urllib.error.HTTPError):
        return exc.code in {408, 409, 429, 500, 502, 503, 504}
    text = str(exc).lower()
    return any(
        token in text
        for token in (
            "winerror 10054",
            "connection reset",
            "forcibly closed",
            "temporarily unavailable",
            "timed out",
            "timeout",
            "remote end closed",
        )
    )


def _friendly_transport_error(exc: BaseException) -> str:
    text = str(exc)
    if "WinError 10054" in text or "forçado o cancelamento" in text or "forcibly closed" in text:
        return (
            "A conexao com a OpenAI foi encerrada pelo servidor ou pela rede durante o envio. "
            "O programa ja tentou novamente. Se persistir, reduza/compacte os PDFs ou tente outra rede."
        )
    if "timed out" in text.lower() or "timeout" in text.lower():
        return (
            "A chamada para a OpenAI demorou demais e expirou. "
            "Tente novamente ou reduza o tamanho/quantidade de paginas dos PDFs."
        )
    return f"Falha de conexao com a OpenAI: {exc}"


def _request_with_retries(request: urllib.request.Request, *, timeout_seconds: int) -> Mapping[str, object]:
    last_error: BaseException | None = None
    for attempt in range(1, OPENAI_RETRY_ATTEMPTS + 1):
        try:
            with urllib.request.urlopen(request, timeout=timeout_seconds) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not isinstance(payload, Mapping):
                raise MemorialAiError("OpenAI retornou resposta invalida.")
            return payload
        except urllib.error.HTTPError as exc:
            raw = exc.read().decode("utf-8", errors="replace")
            message = _openai_error_message(raw)
            if exc.code == 429 and "quota" in message.lower():
                raise MemorialAiError(
                    "A chave OpenAI esta sem cota/credito ativo na API. "
                    "Verifique billing/credits em https://platform.openai.com/settings/organization/billing."
                ) from exc
            last_error = MemorialAiError(f"OpenAI retornou erro {exc.code}: {message}")
            if not _is_retryable_error(exc) or attempt >= OPENAI_RETRY_ATTEMPTS:
                raise last_error from exc
        except Exception as exc:
            last_error = exc
            if not _is_retryable_error(exc) or attempt >= OPENAI_RETRY_ATTEMPTS:
                raise MemorialAiError(_friendly_transport_error(exc)) from exc
        time.sleep(min(2 * attempt, 6))
    raise MemorialAiError(_friendly_transport_error(last_error or RuntimeError("erro desconhecido")))


def _multipart_form_data(fields: Mapping[str, str], files: Mapping[str, Path]) -> tuple[bytes, str]:
    boundary = f"----DOCASSISTENTE{int(time.time() * 1000)}"
    chunks: list[bytes] = []
    for name, value in fields.items():
        chunks.extend(
            [
                f"--{boundary}\r\n".encode("ascii"),
                f'Content-Disposition: form-data; name="{name}"\r\n\r\n'.encode("ascii"),
                str(value).encode("utf-8"),
                b"\r\n",
            ]
        )
    for name, path in files.items():
        chunks.extend(
            [
                f"--{boundary}\r\n".encode("ascii"),
                (
                    f'Content-Disposition: form-data; name="{name}"; filename="{path.name}"\r\n'
                    "Content-Type: application/octet-stream\r\n\r\n"
                ).encode("utf-8"),
                path.read_bytes(),
                b"\r\n",
            ]
        )
    chunks.append(f"--{boundary}--\r\n".encode("ascii"))
    return b"".join(chunks), boundary


def _upload_file(api_key: str, path: Path, *, timeout_seconds: int) -> str:
    body, boundary = _multipart_form_data({"purpose": "user_data"}, {"file": path})
    request = urllib.request.Request(
        FILES_URL,
        data=body,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": f"multipart/form-data; boundary={boundary}",
        },
        method="POST",
    )
    payload = _request_with_retries(request, timeout_seconds=timeout_seconds)
    file_id = payload.get("id")
    if not isinstance(file_id, str) or not file_id.strip():
        raise MemorialAiError(f"OpenAI nao retornou file_id para {path.name}.")
    return file_id.strip()


def _delete_uploaded_file(api_key: str, file_id: str, *, timeout_seconds: int = 30) -> None:
    if not file_id:
        return
    request = urllib.request.Request(
        f"{FILES_URL}/{file_id}",
        headers={"Authorization": f"Bearer {api_key}"},
        method="DELETE",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout_seconds):
            pass
    except Exception:
        pass


def _extract_response_text(payload: Mapping[str, object]) -> str:
    direct = payload.get("output_text")
    if isinstance(direct, str) and direct.strip():
        return direct.strip()

    parts: list[str] = []
    output = payload.get("output")
    if isinstance(output, list):
        for item in output:
            if not isinstance(item, Mapping):
                continue
            content = item.get("content")
            if not isinstance(content, list):
                continue
            for block in content:
                if not isinstance(block, Mapping):
                    continue
                text = block.get("text")
                if isinstance(text, str) and text.strip():
                    parts.append(text.strip())
    text = "\n\n".join(parts).strip()
    if not text:
        status = payload.get("status")
        incomplete = payload.get("incomplete_details")
        if status == "incomplete" and isinstance(incomplete, Mapping):
            reason = incomplete.get("reason") or "motivo nao informado"
            raise MemorialAiError(f"A resposta da OpenAI ficou incompleta. Motivo: {reason}.")
        raise MemorialAiError("A resposta da OpenAI nao trouxe texto utilizavel.")
    return text


def _dedupe_line_key(line: str) -> str:
    stripped = str(line or "").strip()
    if not stripped:
        return ""
    if IMAGE_MARKER_RE.match(stripped) or LEGACY_FIGURE_MARKER_RE.match(stripped):
        return ""
    if re.fullmatch(r"\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+\|?", stripped):
        return ""
    if stripped.startswith("|") and stripped.endswith("|"):
        return ""
    stripped = re.sub(r"^#{1,6}\s+", "", stripped)
    previous = None
    while previous != stripped:
        previous = stripped
        stripped = BULLET_PREFIX_RE.sub("", stripped).strip()
        stripped = re.sub(r"^\d+(?:\.\d+)*[\.)]?\s+", "", stripped).strip()
    stripped = stripped.replace("**", "").replace("__", "").replace("`", "")
    stripped = (
        stripped.replace("“", '"')
        .replace("”", '"')
        .replace("‘", "'")
        .replace("’", "'")
    )
    stripped = unicodedata.normalize("NFKD", stripped)
    stripped = "".join(ch for ch in stripped if not unicodedata.combining(ch))
    stripped = re.sub(r"[^0-9A-Za-z]+", " ", stripped)
    stripped = re.sub(r"\s+", " ", stripped).strip()
    return stripped.casefold()


def _dedupe_line_sequence(lines: list[str]) -> list[str]:
    kept: list[str] = []
    last_key = ""
    recent_keys: list[str] = []
    for line in lines:
        key = _dedupe_line_key(line)
        repeated_recent = key and len(key) >= DEDUPE_MIN_RECENT_CHARS and key in recent_keys
        if key and (key == last_key or repeated_recent):
            continue
        kept.append(line)
        if key:
            last_key = key
            recent_keys.append(key)
            if len(recent_keys) > DEDUPE_RECENT_WINDOW:
                recent_keys = recent_keys[-DEDUPE_RECENT_WINDOW:]
    return kept


def _dedupe_block_key(block: list[str]) -> str:
    clean_lines = [str(line or "").strip() for line in block if str(line or "").strip()]
    if not clean_lines:
        return ""
    if any(IMAGE_MARKER_RE.match(line) or LEGACY_FIGURE_MARKER_RE.match(line) for line in clean_lines):
        return ""
    if all("|" in line for line in clean_lines):
        return ""
    return _dedupe_line_key(" ".join(clean_lines))


def dedupe_repeated_memorial_lines(text: str) -> str:
    """Remove repeated paragraph/list variants produced by the AI."""
    lines = str(text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    output: list[str] = []
    block: list[str] = []
    recent_block_keys: list[str] = []

    def flush_block() -> None:
        nonlocal block, recent_block_keys
        if not block:
            return
        block_lines = _dedupe_line_sequence(block)
        key = _dedupe_block_key(block_lines)
        repeated = key and len(key) >= DEDUPE_MIN_RECENT_CHARS and key in recent_block_keys
        if not repeated:
            if output and output[-1].strip():
                output.append("")
            output.extend(block_lines)
            if key:
                recent_block_keys.append(key)
                if len(recent_block_keys) > DEDUPE_RECENT_WINDOW:
                    recent_block_keys = recent_block_keys[-DEDUPE_RECENT_WINDOW:]
        block = []

    for line in lines:
        if line.strip():
            block.append(line)
        else:
            flush_block()
    flush_block()
    return "\n".join(output).strip()


def _remove_paragraph(paragraph) -> None:
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def _dedupe_document_paragraphs(document: Document) -> None:
    last_key = ""
    recent_keys: list[str] = []
    for paragraph in list(document.paragraphs):
        key = _dedupe_line_key(paragraph.text)
        if not key:
            continue
        repeated_recent = len(key) >= DEDUPE_MIN_RECENT_CHARS and key in recent_keys
        if key == last_key or repeated_recent:
            _remove_paragraph(paragraph)
            continue
        last_key = key
        recent_keys.append(key)
        if len(recent_keys) > DEDUPE_RECENT_WINDOW:
            recent_keys = recent_keys[-DEDUPE_RECENT_WINDOW:]


def _build_user_text(prompt: str, data: Mapping[str, object], *, document_kind: str = "memorial de calculo do mezanino") -> str:
    extra = str(data.get("dados_complementares") or "").strip()
    reference_context = str(data.get("reference_context") or "").strip()
    mode = str(data.get("modo_saida") or "AUTO").strip() or "AUTO"
    supplemental_name = str(data.get("descritivo_pdf_nome") or "").strip()
    letterhead_name = str(data.get("papel_timbrado_nome") or "").strip()
    manual_name = str(data.get("manual_pdf_nome") or "").strip()
    fields = [
        f"MODO_SAIDA solicitado pelo programa: {mode}",
        f"Cliente/expositor informado: {data.get('cliente') or 'nao informado'}",
        f"Evento informado: {data.get('evento') or 'nao informado'}",
        f"Local informado: {data.get('local') or 'nao informado'}",
        f"Stand/pavilhao informado: {data.get('stand_identificacao') or 'nao informado'}",
        f"Tipo de documento solicitado: {document_kind}",
        "Anexos enviados pelo programa:",
        "- projeto tecnico/3D em PDF",
        f"- manual/criterios/documento complementar em PDF: {manual_name or 'nao enviado'}",
        f"- descritivo/dados complementares em PDF: {supplemental_name or 'nao enviado'}",
        f"- papel timbrado DOCX: {letterhead_name or 'nao encontrado'}",
    ]
    if extra:
        fields.append("Dados complementares informados pelo usuario:")
        fields.append(extra)
    if reference_context:
        fields.append("Referencias internas de modelos e exemplos da empresa:")
        fields.append(reference_context)
    return "\n\n".join(
        [
            prompt,
            "INSTRUCAO DE RETORNO PARA O PROGRAMA:",
            (
                "Entregue somente o conteudo final do memorial em Markdown limpo, sem bloco de codigo, "
                "sem links ficticios de arquivo, sem comentarios sobre o processo e sem explicar que voce e uma IA. "
                "Use titulos, paragrafos e tabelas Markdown quando fizer sentido. "
                "Nao repita o mesmo dado em duas linhas consecutivas; por exemplo, se escrever 'Cliente: X', "
                "nao escreva logo abaixo '- Cliente: X'. "
                "Quando uma imagem do projeto precisar aparecer em um ponto especifico do memorial, escreva uma linha isolada "
                "no formato [[IMAGEM_PROJETO_PAGINA:N|Legenda da figura]], trocando N pelo numero da pagina do PDF do projeto/3D. "
                "Coloque o marcador exatamente no local onde a imagem deve entrar, por exemplo apos o objeto, descricao da estrutura, "
                "criterios de calculo ou conclusao, conforme o conteudo da pagina. "
                "Nao tente gerar PDF, DOCX ou links. O programa aplicara o papel timbrado DOCX, "
                "substituira os marcadores pelas imagens corretas e exportara apenas o PDF final localmente."
            ),
            "\n".join(fields),
        ]
    )


def generate_memorial_from_pdfs(
    *,
    api_key: str,
    model: str,
    project_pdf: str | Path,
    manual_pdf: str | Path,
    data: Mapping[str, object],
    supplemental_pdf: str | Path | None = None,
    timeout_seconds: int = 240,
    prompt_filename: str = PROMPT_FILENAME,
    document_kind: str = "memorial de calculo do mezanino",
    manual_required: bool = True,
) -> str:
    key = str(api_key or "").strip()
    if not key:
        raise MemorialAiError("Informe uma chave OpenAI ou configure OPENAI_API_KEY.")
    project, manual, supplemental = validate_pdf_attachments(
        project_pdf,
        manual_pdf,
        supplemental_pdf,
        manual_required=manual_required,
    )
    letterhead = load_letterhead_docx_path()
    prompt = load_company_prompt(prompt_filename)
    content: list[dict[str, object]] = []
    uploaded_file_ids: list[str] = []

    def add_uploaded_input(path: Path, label: str) -> str:
        try:
            file_id = _upload_file(key, path, timeout_seconds=timeout_seconds)
        except MemorialAiError as exc:
            raise MemorialAiError(f"Falha ao enviar {label} para a OpenAI: {exc}") from exc
        uploaded_file_ids.append(file_id)
        content.append({"type": "input_file", "file_id": file_id})
        return file_id

    add_uploaded_input(project, f"Projeto tecnico/3D ({project.name})")
    enriched_data = dict(data)
    if manual:
        add_uploaded_input(manual, f"Manual/criterios/documento complementar ({manual.name})")
        enriched_data["manual_pdf_nome"] = manual.name
    if supplemental:
        add_uploaded_input(supplemental, f"Descritivo/dados complementares ({supplemental.name})")
        enriched_data["descritivo_pdf_nome"] = supplemental.name
    if letterhead:
        add_uploaded_input(validate_docx(letterhead, "Papel timbrado"), f"Papel timbrado ({letterhead.name})")
        enriched_data = dict(enriched_data)
        enriched_data["papel_timbrado_nome"] = letterhead.name
    content.append({"type": "input_text", "text": _build_user_text(prompt, enriched_data, document_kind=document_kind)})
    try:
        body = {
            "model": str(model or DEFAULT_MODEL).strip() or DEFAULT_MODEL,
            "input": [{"role": "user", "content": content}],
            "reasoning": {"effort": "medium"},
            "max_output_tokens": 12000,
        }
        request = urllib.request.Request(
            RESPONSES_URL,
            data=json.dumps(body).encode("utf-8"),
            headers={
                "Authorization": f"Bearer {key}",
                "Content-Type": "application/json",
            },
            method="POST",
        )
        response_payload = _request_with_retries(request, timeout_seconds=timeout_seconds)
        return dedupe_repeated_memorial_lines(_extract_response_text(response_payload))
    finally:
        for file_id in uploaded_file_ids:
            _delete_uploaded_file(key, file_id)


def _is_markdown_table(lines: list[str], index: int) -> bool:
    if index + 1 >= len(lines):
        return False
    return "|" in lines[index] and re.search(r"\|\s*:?-{3,}:?\s*\|", lines[index + 1])


def _split_table_row(line: str) -> list[str]:
    stripped = line.strip().strip("|")
    return [cell.strip() for cell in stripped.split("|")]


def _add_markdown_table(document: Document, table_lines: list[str]) -> None:
    rows = [_split_table_row(line) for line in table_lines if not re.search(r"^\s*\|?\s*:?-{3,}:?", line)]
    if not rows:
        return
    max_cols = max(len(row) for row in rows)
    table = document.add_table(rows=len(rows), cols=max_cols)
    try:
        table.style = "Table Grid"
    except Exception:
        pass
    for row_index, row in enumerate(rows):
        for col_index in range(max_cols):
            table.cell(row_index, col_index).text = row[col_index] if col_index < len(row) else ""


def _add_heading_safe(document: Document, text: str, level: int) -> None:
    try:
        document.add_heading(text, level=level)
        return
    except Exception:
        pass
    paragraph = document.add_paragraph()
    run = paragraph.add_run(text)
    run.bold = True
    run.font.size = Pt(max(10, 16 - level))


def _add_paragraph_safe(document: Document, text: str, *, style: str | None = None, prefix: str = "") -> None:
    if style:
        try:
            document.add_paragraph(text, style=style)
            return
        except Exception:
            pass
    document.add_paragraph(f"{prefix}{text}")


def _append_pdf_visual_pages(
    document: Document,
    pdf_path: str | Path,
    *,
    title: str,
    max_pages: int = MAX_PROJECT_VISUAL_PAGES,
) -> None:
    source = Path(pdf_path).resolve()
    if not source.is_file():
        return
    try:
        pdf = fitz.open(str(source))
    except Exception as exc:
        document.add_paragraph(f"Nao foi possivel anexar imagens de {source.name}: {exc}")
        return

    try:
        page_count = len(pdf)
        if page_count <= 0:
            return
        document.add_page_break()
        _add_heading_safe(document, title, 1)
        document.add_paragraph(
            f"Imagens extraidas automaticamente do arquivo {source.name} para conferencia visual do memorial."
        )
        pages_to_render = min(page_count, max_pages)
        zoom = PROJECT_VISUAL_DPI / 72
        matrix = fitz.Matrix(zoom, zoom)
        for index in range(pages_to_render):
            page = pdf.load_page(index)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            image_stream = io.BytesIO(pix.tobytes("png"))
            _add_heading_safe(document, f"Prancha / imagem do projeto - pagina {index + 1}", 2)
            document.add_picture(image_stream, width=Inches(6.6))
        if page_count > pages_to_render:
            document.add_paragraph(
                f"O arquivo possui {page_count} paginas; foram anexadas as primeiras {pages_to_render} para controlar o tamanho do PDF final."
            )
    finally:
        pdf.close()


def _insert_pdf_page_image(
    document: Document,
    pdf_path: str | Path,
    page_number: int,
    *,
    caption: str = "",
) -> bool:
    source = Path(pdf_path).resolve()
    if not source.is_file():
        document.add_paragraph(f"Imagem do projeto nao inserida: arquivo nao encontrado ({source}).")
        return False
    try:
        pdf = fitz.open(str(source))
    except Exception as exc:
        document.add_paragraph(f"Imagem do projeto nao inserida: nao consegui abrir {source.name}: {exc}")
        return False
    try:
        if page_number < 1 or page_number > len(pdf):
            document.add_paragraph(
                f"Imagem do projeto nao inserida: pagina {page_number} fora do intervalo 1-{len(pdf)}."
            )
            return False
        page = pdf.load_page(page_number - 1)
        zoom = PROJECT_VISUAL_DPI / 72
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        image_stream = io.BytesIO(pix.tobytes("png"))
        document.add_picture(image_stream, width=Inches(6.6))
        if caption:
            paragraph = document.add_paragraph(caption)
            for run in paragraph.runs:
                run.italic = True
        return True
    finally:
        pdf.close()


def markdown_to_docx(
    text: str,
    path: str | Path,
    *,
    template_docx: str | Path | None = None,
    visual_pdf_paths: Iterable[str | Path] | None = None,
) -> Path:
    destination = Path(path).resolve()
    destination.parent.mkdir(parents=True, exist_ok=True)
    template = Path(template_docx).resolve() if template_docx else load_letterhead_docx_path()
    document = Document(str(template)) if template and template.is_file() else Document()
    styles = document.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(10)

    lines = dedupe_repeated_memorial_lines(text).replace("\r\n", "\n").replace("\r", "\n").split("\n")
    visual_paths = [Path(path).resolve() for path in (visual_pdf_paths or [])]
    primary_visual_pdf = visual_paths[0] if visual_paths else None
    inserted_visual_markers = 0
    legacy_visual_index = 1
    index = 0
    while index < len(lines):
        line = lines[index].rstrip()
        stripped = line.strip()
        if not stripped:
            index += 1
            continue
        marker = IMAGE_MARKER_RE.match(stripped)
        if marker:
            if primary_visual_pdf:
                page_number = int(marker.group(1))
                caption = (marker.group(2) or f"Figura - pagina {page_number} do projeto recebido.").strip()
                if _insert_pdf_page_image(document, primary_visual_pdf, page_number, caption=caption):
                    inserted_visual_markers += 1
            else:
                document.add_paragraph("Marcador de imagem ignorado: PDF do projeto nao informado.")
            index += 1
            continue
        if LEGACY_FIGURE_MARKER_RE.match(stripped):
            if primary_visual_pdf:
                caption = stripped.strip("[]").replace("INSERIR ", "").strip()
                if _insert_pdf_page_image(document, primary_visual_pdf, legacy_visual_index, caption=caption):
                    inserted_visual_markers += 1
                    legacy_visual_index += 1
            else:
                document.add_paragraph(stripped)
            index += 1
            continue
        if _is_markdown_table(lines, index):
            table_lines = [line]
            index += 1
            table_lines.append(lines[index])
            index += 1
            while index < len(lines) and "|" in lines[index]:
                table_lines.append(lines[index])
                index += 1
            _add_markdown_table(document, table_lines)
            continue
        heading = re.match(r"^(#{1,4})\s+(.+)$", stripped)
        if heading:
            level = min(len(heading.group(1)), 4)
            _add_heading_safe(document, heading.group(2).strip(), level)
        elif re.match(r"^[-*]\s+", stripped):
            _add_paragraph_safe(document, re.sub(r"^[-*]\s+", "", stripped), style="List Bullet", prefix="- ")
        elif re.match(r"^\d+\.\s+", stripped):
            _add_paragraph_safe(document, re.sub(r"^\d+\.\s+", "", stripped), style="List Number", prefix="1. ")
        else:
            document.add_paragraph(stripped)
        index += 1

    if visual_paths and inserted_visual_markers == 0:
        for visual_pdf in visual_paths:
            _append_pdf_visual_pages(document, visual_pdf, title="Anexos visuais do projeto")
    _dedupe_document_paragraphs(document)
    document.save(str(destination))
    return destination


def export_docx_to_pdf(docx_path: str | Path, pdf_path: str | Path | None = None) -> Path | None:
    source = Path(docx_path).resolve()
    destination = Path(pdf_path).resolve() if pdf_path else source.with_suffix(".pdf")
    destination.parent.mkdir(parents=True, exist_ok=True)

    if os.name == "nt":
        try:
            import pythoncom  # type: ignore
            import win32com.client  # type: ignore

            pythoncom.CoInitialize()
            word = None
            document = None
            try:
                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                document = word.Documents.Open(str(source), ReadOnly=True)
                document.SaveAs(str(destination), FileFormat=17)
            finally:
                if document is not None:
                    document.Close(False)
                if word is not None:
                    word.Quit()
                pythoncom.CoUninitialize()
            if destination.is_file() and destination.read_bytes()[:4] == b"%PDF":
                return destination
        except Exception:
            pass

    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        try:
            subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(destination.parent),
                    str(source),
                ],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                timeout=120,
            )
            converted = destination.parent / f"{source.stem}.pdf"
            if converted.exists() and converted != destination:
                if destination.exists():
                    destination.unlink()
                converted.replace(destination)
            if destination.is_file() and destination.read_bytes()[:4] == b"%PDF":
                return destination
        except Exception:
            pass

    return None


def write_memorial_outputs(output_dir: str | Path, text: str, data: Mapping[str, object]) -> tuple[Path, Path, Path | None]:
    folder = Path(output_dir).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = safe_filename(str(data.get("cliente") or data.get("evento") or "memorial_mezanino"))
    docx_path = folder / f"memorial_mezanino_ia_{base}_{timestamp}.docx"
    txt_path = folder / f"memorial_mezanino_ia_{base}_{timestamp}.txt"
    pdf_path = folder / f"memorial_mezanino_ia_{base}_{timestamp}.pdf"
    markdown_to_docx(text, docx_path)
    txt_path.write_text(str(text).strip() + "\n", encoding="utf-8")
    generated_pdf = export_docx_to_pdf(docx_path, pdf_path)
    return docx_path, txt_path, generated_pdf


def build_memorial_pdf_only(
    output_dir: str | Path,
    text: str,
    data: Mapping[str, object],
    *,
    project_pdf: str | Path,
    final_pdf_name: str | None = None,
) -> Path:
    folder = Path(output_dir).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = safe_filename(str(data.get("cliente") or data.get("evento") or "memorial_mezanino"))
    pdf_path = folder / (final_pdf_name or f"memorial_mezanino_{base}_{timestamp}.pdf")
    docx_path = folder / f"__temp_memorial_mezanino_{base}_{timestamp}.docx"

    markdown_to_docx(text, docx_path, visual_pdf_paths=[project_pdf])
    generated_pdf = export_docx_to_pdf(docx_path, pdf_path)
    try:
        docx_path.unlink(missing_ok=True)
    except Exception:
        pass
    if not generated_pdf or not generated_pdf.is_file():
        raise MemorialAiError(
            "Nao consegui exportar o memorial para PDF. Verifique se o Microsoft Word ou LibreOffice esta instalado e funcionando neste computador."
        )
    return generated_pdf
