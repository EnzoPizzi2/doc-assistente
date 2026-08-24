# -*- coding: utf-8 -*-
"""Generate RRT technical descriptions with the OpenAI Responses API."""
from __future__ import annotations

import base64
import json
import mimetypes
import os
import re
import time
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Iterable, Mapping


RESPONSES_URL = "https://api.openai.com/v1/responses"
FILES_URL = "https://api.openai.com/v1/files"
DEFAULT_MODEL = os.environ.get("DOC_RRT_OPENAI_MODEL") or os.environ.get("OPENAI_MODEL") or "gpt-5-mini"
SUPPORTED_IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp"}
SUPPORTED_PDF_SUFFIXES = {".pdf"}
SUPPORTED_ATTACHMENT_SUFFIXES = SUPPORTED_IMAGE_SUFFIXES | SUPPORTED_PDF_SUFFIXES
MAX_ATTACHMENTS = 20
MAX_IMAGE_BYTES = 20 * 1024 * 1024
MAX_PDF_BYTES = 50 * 1024 * 1024
MAX_TOTAL_ATTACHMENT_BYTES = 90 * 1024 * 1024
OPENAI_RETRY_ATTEMPTS = 3

RRT_FLAG_TEXTS: list[tuple[str, str, str]] = [
    (
        "autoportante",
        "Autoportante",
        "A estrutura e autoportante, sem utilizacao de suspensao aerea, atendendo as normas tecnicas aplicaveis, incluindo ABNT NBR 6120 e NBR 9050.",
    ),
    (
        "testeira_aerea",
        "Testeira aerea",
        "Testeira aerea construida em marcenaria e materiais complementares, destinada a identificacao visual do estande. A sustentacao sera realizada por cabos de aco fixados aos pontos de ancoragem disponibilizados pelo pavilhao, garantindo estabilidade e seguranca estrutural durante todo o evento.",
    ),
    (
        "piso_elevado",
        "Piso elevado",
        "O piso sera elevado em estrutura de madeira, com acabamento superior e rampa de acesso conforme ABNT NBR 9050.",
    ),
    (
        "piso_pavilhao",
        "Piso pavilhao",
        "MDF ou forracao aplicado diretamente no piso do pavilhao conforme indicacao no projeto.",
    ),
    (
        "eletrica",
        "Eletrica",
        "A instalacao eletrica sera executada com distribuicao a partir de quadro eletrico com disjuntores na area de apoio, utilizando cabeamento dimensionado de acordo com o consumo de energia, com circuitos setorizados para iluminacao e tomadas. A indicacao de consumo em kVA sera descrita na atividade tecnica da RRT.",
    ),
    (
        "acessibilidade",
        "Acessibilidade",
        "O estande contara com rampa de acessibilidade destinada ao acesso de pessoas com deficiencia ou mobilidade reduzida, executada em conformidade com os criterios estabelecidos pela ABNT, especialmente pela ABNT NBR 9050.",
    ),
    (
        "escada",
        "Escada",
        "Quando houver pavimento superior ou mezanino, mencionar acesso por escada conforme projeto e uso temporario do estande.",
    ),
    (
        "guarda_corpo",
        "Guarda-corpo",
        "Quando houver mezanino, escada, plataforma ou guarda-corpo visivel no projeto, mencionar protecoes laterais e elementos de seguranca conforme projeto.",
    ),
    (
        "estrutura_metalica",
        "Estrutura metalica/mista",
        "Quando aplicavel, descrever estrutura temporaria metalica, mista ou em marcenaria, com apoios, travamentos e montagem conforme projeto fornecido.",
    ),
    (
        "memorial_calculo",
        "Memorial de calculo disponivel",
        "Quando houver memorial de calculo informado, mencionar que os elementos estruturais temporarios seguem projeto e memorial especifico fornecido/anexo, sem inserir formulas ou dimensionamento numerico no texto da RRT.",
    ),
]


class DescritivoError(RuntimeError):
    """Raised when description generation cannot continue safely."""


def available_api_key() -> str:
    return (os.environ.get("DOC_RRT_OPENAI_API_KEY") or os.environ.get("OPENAI_API_KEY") or "").strip()


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value or "").strip())
    cleaned = cleaned.strip("._-")
    return cleaned[:80] or "stand"


def validate_attachment_paths(paths: Iterable[str | Path]) -> list[Path]:
    attachments: list[Path] = []
    total_size = 0
    for item in paths:
        path = Path(item).resolve()
        suffix = path.suffix.lower()
        if not path.is_file():
            raise DescritivoError(f"Arquivo nao encontrado: {path}")
        if suffix not in SUPPORTED_ATTACHMENT_SUFFIXES:
            raise DescritivoError(f"Formato nao suportado: {path.name}. Use JPG, PNG, WEBP ou PDF.")
        size = path.stat().st_size
        if size <= 0:
            raise DescritivoError(f"Arquivo vazio: {path.name}")
        if suffix in SUPPORTED_IMAGE_SUFFIXES and size > MAX_IMAGE_BYTES:
            raise DescritivoError(f"Imagem acima de 20 MB: {path.name}")
        if suffix in SUPPORTED_PDF_SUFFIXES and size > MAX_PDF_BYTES:
            raise DescritivoError(f"PDF acima de 50 MB: {path.name}")
        total_size += size
        attachments.append(path)
    if not attachments:
        raise DescritivoError("Selecione pelo menos uma imagem ou PDF do stand.")
    if len(attachments) > MAX_ATTACHMENTS:
        raise DescritivoError(f"Selecione no maximo {MAX_ATTACHMENTS} arquivos por geracao.")
    if total_size > MAX_TOTAL_ATTACHMENT_BYTES:
        raise DescritivoError("A soma dos arquivos passa de 90 MB. Reduza ou divida os anexos antes de enviar.")
    return attachments


def validate_image_paths(paths: Iterable[str | Path]) -> list[Path]:
    """Compatibility wrapper. The descritivo flow now accepts images and PDFs."""
    return validate_attachment_paths(paths)


def _field(label: str, value: object) -> str:
    text = str(value or "").strip()
    return f"- {label}: {text}" if text else f"- {label}: nao informado"


def _selected_flag_lines(data: Mapping[str, object]) -> list[str]:
    lines: list[str] = []
    for key, label, text in RRT_FLAG_TEXTS:
        if bool(data.get(key)):
            lines.append(f"- {label}: {text}")
    return lines


def build_prompt(data: Mapping[str, object]) -> str:
    selected_flag_lines = _selected_flag_lines(data)
    flags_text = "\n".join(selected_flag_lines) if selected_flag_lines else "- Nenhum item tecnico predefinido selecionado."
    has_mezzanine = bool(data.get("escada")) or bool(data.get("guarda_corpo")) or bool(data.get("memorial_calculo"))
    has_calculation = bool(data.get("memorial_calculo"))

    return "\n".join(
        [
            "Voce deve gerar um descritivo tecnico em portugues do Brasil para preencher o campo Descricao do Servico/Objeto da RRT no SICCAU.",
            "O descritivo e para estande efemero/temporario de evento, com base nos anexos enviados e nos itens tecnicos marcados pelo usuario.",
            "Analise todos os anexos enviados pelo programa: imagens, renders, plantas, cortes, manuais e PDFs complementares.",
            "O resultado deve ser pronto para copiar no formulario da RRT.",
            "",
            "Regras obrigatorias:",
            "1. Escreva somente o texto final do descritivo, sem titulo, sem lista, sem explicacoes e sem markdown.",
            "2. Use linguagem tecnica objetiva, formal e adequada ao SICCAU, em 1 a 3 paragrafos.",
            "3. Nao invente medidas, cargas, materiais, normas, calculos, consumo eletrico ou documentos que nao estejam visiveis nos anexos ou selecionados nos itens tecnicos.",
            "4. Quando o usuario marcou um item tecnico predefinido, use aquele conteudo como base do texto, adaptando a redacao para ficar natural no paragrafo.",
            "5. Se um item marcado contrariar claramente os anexos, use linguagem cautelosa e priorize o que estiver em PDF tecnico/manual/projeto.",
            "6. Nao prometa aprovacao, seguranca absoluta, conformidade total, liberacao do evento ou aprovacao do CAU/pavilhao.",
            "7. Nao cite ART, CREA ou outra profissao. Use RRT e responsabilidade tecnica de arquitetura/urbanismo apenas pelo objeto descrito.",
            "8. Nao apresente formulas, memoria de calculo ou dimensionamento estrutural numerico nesse descritivo.",
            "9. Quando algum dado vier dos anexos mas nao for declarado, descreva com cautela: 'conforme elementos aparentes no projeto/anexos'.",
            "10. Quando algum item tecnico estiver marcado mas nao estiver claro nos anexos, escreva de forma cautelosa: 'conforme informacoes declaradas'.",
            "11. Evite frases negativas ou de duvida no texto final. Se uma afirmacao nao estiver sustentada, omita ou limite o escopo.",
            "",
            "Conteudo que o texto deve cobrir quando aplicavel:",
            "- caracterizacao geral do estande e dos elementos aparentes nos anexos;",
            "- dimensoes ou medidas somente se forem indispensaveis para entender o escopo e estiverem claramente nos anexos;",
            "- carater efemero/temporario da montagem, com desmontagem apos o evento;",
            "- finalidade do stand, uso das areas e elementos principais visiveis no projeto;",
            "- estrutura autoportante, testeira aerea, piso elevado, piso direto no pavilhao, escada, guarda-corpo, eletrica e acessibilidade quando selecionados ou visiveis;",
            "- montagem, estabilidade, apoios, travamentos, compatibilizacao com instalacoes e desmontagem.",
            "",
            "Itens tecnicos predefinidos selecionados pelo usuario, em ordem de prioridade da empresa:",
            flags_text,
            "",
            "Orientacoes especificas:",
            "Se houver mezanino, pavimento superior, escada ou guarda-corpo, mencione esses elementos como temporarios, vinculados ao projeto e aos anexos.",
            (
                "Como ha memorial de calculo informado, inclua uma frase curta indicando que os elementos estruturais temporarios serao executados conforme projeto e memorial de calculo especifico fornecido/anexo."
                if has_calculation
                else "Como nao ha memorial de calculo informado, nao afirme que existe calculo, laudo, dimensionamento ou memorial anexo."
            ),
            "Nao use a palavra 'aprovado'. Prefira 'previsto', 'declarado', 'conforme projeto', 'conforme anexos' ou 'conforme informacoes fornecidas'.",
            "Se nao houver mezanino, nao force mencao a pavimento superior.",
            f"Controle interno: ha_mezanino={'sim' if has_mezzanine else 'nao'}; memorial_calculo={'sim' if has_calculation else 'nao'}. Nao reproduza esta linha no texto final.",
        ]
    )


def _image_to_data_url(path: Path) -> str:
    mime_type = mimetypes.guess_type(path.name)[0] or "image/jpeg"
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime_type};base64,{encoded}"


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
    if "WinError 10054" in text or "forcibly closed" in text:
        return (
            "A conexao com a OpenAI foi encerrada pelo servidor ou pela rede durante o envio. "
            "O programa ja tentou novamente. Se persistir, reduza/compacte os PDFs ou tente outra rede."
        )
    if "timed out" in text.lower() or "timeout" in text.lower():
        return "A chamada para a OpenAI demorou demais e expirou. Tente novamente ou reduza o tamanho dos anexos."
    return f"Falha de conexao com a OpenAI: {exc}"


def _request_with_retries(request: urllib.request.Request, *, timeout_seconds: int) -> Mapping[str, object]:
    last_error: BaseException | None = None
    for attempt in range(1, OPENAI_RETRY_ATTEMPTS + 1):
        try:
            with urllib.request.urlopen(request, timeout=timeout_seconds) as response:
                payload = json.loads(response.read().decode("utf-8"))
            if not isinstance(payload, Mapping):
                raise DescritivoError("OpenAI retornou resposta invalida.")
            return payload
        except urllib.error.HTTPError as exc:
            raw = exc.read().decode("utf-8", errors="replace")
            message = _openai_error_message(raw)
            if exc.code == 429 and "quota" in message.lower():
                raise DescritivoError(
                    "A chave OpenAI esta sem cota/credito ativo na API. "
                    "Verifique billing/credits em https://platform.openai.com/settings/organization/billing."
                ) from exc
            last_error = DescritivoError(f"OpenAI retornou erro {exc.code}: {message}")
            if not _is_retryable_error(exc) or attempt >= OPENAI_RETRY_ATTEMPTS:
                raise last_error from exc
        except Exception as exc:
            last_error = exc
            if not _is_retryable_error(exc) or attempt >= OPENAI_RETRY_ATTEMPTS:
                raise DescritivoError(_friendly_transport_error(exc)) from exc
        time.sleep(min(2 * attempt, 6))
    raise DescritivoError(_friendly_transport_error(last_error or RuntimeError("erro desconhecido")))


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
        raise DescritivoError(f"OpenAI nao retornou file_id para {path.name}.")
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
            raise DescritivoError(
                f"A resposta da OpenAI ficou incompleta antes de gerar texto. Motivo: {reason}."
            )
        raise DescritivoError("A resposta da OpenAI nao trouxe texto utilizavel.")
    return text


def generate_descritivo(
    *,
    api_key: str,
    model: str,
    image_paths: Iterable[str | Path] | None = None,
    attachment_paths: Iterable[str | Path] | None = None,
    data: Mapping[str, object],
    timeout_seconds: int = 120,
) -> str:
    key = str(api_key or "").strip()
    if not key:
        raise DescritivoError("Informe uma chave OpenAI ou configure OPENAI_API_KEY.")
    selected_attachments = validate_attachment_paths(attachment_paths if attachment_paths is not None else (image_paths or []))
    prompt = build_prompt(data)
    content: list[dict[str, object]] = []
    uploaded_file_ids: list[str] = []

    try:
        for attachment in selected_attachments:
            suffix = attachment.suffix.lower()
            if suffix in SUPPORTED_PDF_SUFFIXES:
                file_id = _upload_file(key, attachment, timeout_seconds=timeout_seconds)
                uploaded_file_ids.append(file_id)
                content.append({"type": "input_file", "file_id": file_id})
            else:
                content.append({"type": "input_image", "image_url": _image_to_data_url(attachment)})
        content.append({"type": "input_text", "text": prompt})

        body = {
            "model": str(model or DEFAULT_MODEL).strip() or DEFAULT_MODEL,
            "input": [{"role": "user", "content": content}],
            "reasoning": {"effort": "minimal"},
            "max_output_tokens": 2200,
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
        return _extract_response_text(response_payload)
    finally:
        for file_id in uploaded_file_ids:
            _delete_uploaded_file(key, file_id)


def write_descritivo_txt(output_dir: str | Path, description: str, data: Mapping[str, object]) -> Path:
    folder = Path(output_dir).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = safe_filename(str(data.get("cliente") or data.get("evento") or "stand_rrt"))
    path = folder / f"descritivo_rrt_{base}_{timestamp}.txt"
    path.write_text(str(description).strip() + "\n", encoding="utf-8")
    return path
