# -*- coding: utf-8 -*-
"""Readable, versioned TXT records for emitted and consulted RRTs."""
from __future__ import annotations

import hashlib
import json
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Mapping, Optional


DESCRIPTION_START = "descricao_servico_inicio"
DESCRIPTION_END = "descricao_servico_fim"
ACTIVITY_PREFIX = "atividade="


def _now() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _sanitize(value: str) -> str:
    safe = re.sub(r"[^\w.\-]+", "_", str(value or ""), flags=re.UNICODE).strip("._")
    return safe or "rrt"


def _single_line(value: Any) -> str:
    return re.sub(r"[\r\n]+", " ", str(value or "")).strip()


def _activity(value: Mapping[str, Any]) -> Dict[str, str]:
    return {
        "grupo": _single_line(value.get("grupo", "")),
        "codigo": _single_line(value.get("codigo", "")),
        "quantidade": _single_line(value.get("quantidade", "")),
        "unidade": _single_line(value.get("unidade", "")),
    }


def normalize_record(record: Mapping[str, Any]) -> Dict[str, Any]:
    activities = record.get("atividades", [])
    if not isinstance(activities, list):
        activities = []
    normalized: Dict[str, Any] = {
        "numero_rrt": _single_line(record.get("numero_rrt", "")),
        "versao": int(record.get("versao", 1) or 1),
        "modalidade": _single_line(record.get("modalidade", "")),
        "fluxo": _single_line(record.get("fluxo", "")),
        "formulario_id": _single_line(record.get("formulario_id", "")),
        "formulario_original": _single_line(record.get("formulario_original", "")),
        "capturado_em": _single_line(record.get("capturado_em", "")) or _now(),
        "origem_dados": _single_line(record.get("origem_dados", "")),
        "completude": _single_line(record.get("completude", "")) or "parcial",
        "descricao_servico": str(record.get("descricao_servico", "") or "").strip(),
        "atividades": [_activity(item) for item in activities if isinstance(item, Mapping)],
        "boleto_pdf_central": _single_line(record.get("boleto_pdf_central", "")),
        "boleto_pdf_cliente": _single_line(record.get("boleto_pdf_cliente", "")),
        "linha_digitavel": _single_line(record.get("linha_digitavel", "")),
        "snapshot_hash": _single_line(record.get("snapshot_hash", "")),
    }
    if not normalized["snapshot_hash"]:
        normalized["snapshot_hash"] = record_snapshot_hash(normalized)
    return normalized


def record_snapshot_hash(record: Mapping[str, Any]) -> str:
    stable = {
        "numero_rrt": _single_line(record.get("numero_rrt", "")),
        "modalidade": _single_line(record.get("modalidade", "")),
        "fluxo": _single_line(record.get("fluxo", "")),
        "descricao_servico": str(record.get("descricao_servico", "") or "").strip(),
        "atividades": [
            _activity(item)
            for item in record.get("atividades", [])
            if isinstance(item, Mapping)
        ],
    }
    raw = json.dumps(stable, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def _activity_summary(activities: Iterable[Mapping[str, Any]]) -> str:
    parts: List[str] = []
    for item in activities:
        grupo = _single_line(item.get("grupo", ""))
        codigo = _single_line(item.get("codigo", ""))
        quantidade = _single_line(item.get("quantidade", ""))
        unidade = _single_line(item.get("unidade", ""))
        label = codigo
        if grupo:
            label = f"{grupo}:{codigo}" if codigo else grupo
        details = " ".join(value for value in [quantidade, unidade] if value)
        parts.append(f"{label} {details}".strip())
    return "; ".join(parts)


def render_record(record: Mapping[str, Any]) -> str:
    data = normalize_record(record)
    resumo_atividades = _activity_summary(data["atividades"]) or "nenhuma atividade registrada"
    status_ficha = "confiavel_para_retificacao" if data["completude"] == "completa" else "parcial_inspecionar_editor"
    lines = [
        "# DOC RRT Assistente - ficha versionada de controle",
        "# Use esta ficha pelo Historico > Retificar selecionada ou Retificar RRT > Escolher ficha TXT",
        f"numero_rrt={data['numero_rrt']}",
        f"versao={data['versao']:02d}",
        f"proxima_versao={data['versao'] + 1:02d}",
        f"status_ficha={status_ficha}",
        f"modalidade={data['modalidade']}",
        f"fluxo={data['fluxo']}",
        f"formulario_id={data['formulario_id']}",
        f"formulario_original={data['formulario_original']}",
        f"capturado_em={data['capturado_em']}",
        f"origem_dados={data['origem_dados']}",
        f"completude={data['completude']}",
        f"boleto_pdf_central={data['boleto_pdf_central']}",
        f"boleto_pdf_cliente={data['boleto_pdf_cliente']}",
        f"linha_digitavel={data['linha_digitavel']}",
        f"snapshot_hash={data['snapshot_hash']}",
        f"resumo_atividades={resumo_atividades}",
        f"acao_sugerida=Para retificar, importe esta ficha no DOC RRT Assistente e edite somente as alteracoes reais.",
        "",
        DESCRIPTION_START,
        data["descricao_servico"],
        DESCRIPTION_END,
        "",
        "# grupo|codigo|quantidade|unidade",
    ]
    for item in data["atividades"]:
        lines.append(
            ACTIVITY_PREFIX
            + "|".join(
                [
                    item["grupo"],
                    item["codigo"],
                    item["quantidade"],
                    item["unidade"],
                ]
            )
        )
    return "\n".join(lines).rstrip() + "\n"


def parse_record(path: str | Path) -> Dict[str, Any]:
    source = Path(path)
    lines = source.read_text(encoding="utf-8-sig").splitlines()
    generated_by_assistant = any(
        line.strip().startswith("# DOC RRT Assistente - ficha versionada")
        for line in lines[:5]
    )
    data: Dict[str, Any] = {"atividades": []}
    description: List[str] = []
    in_description = False
    for line in lines:
        stripped = line.strip()
        if stripped == DESCRIPTION_START:
            in_description = True
            continue
        if stripped == DESCRIPTION_END:
            in_description = False
            continue
        if in_description:
            description.append(line)
            continue
        if stripped.startswith(ACTIVITY_PREFIX):
            parts = stripped[len(ACTIVITY_PREFIX) :].split("|", 3)
            while len(parts) < 4:
                parts.append("")
            data["atividades"].append(
                {
                    "grupo": parts[0].strip(),
                    "codigo": parts[1].strip(),
                    "quantidade": parts[2].strip(),
                    "unidade": parts[3].strip(),
                }
            )
            continue
        if "=" not in line or stripped.startswith("#"):
            continue
        key, value = line.split("=", 1)
        data[key.strip()] = value.strip()
    data["descricao_servico"] = "\n".join(description).strip()
    try:
        data["versao"] = int(str(data.get("versao", "1")))
    except Exception:
        data["versao"] = 1
    normalized = normalize_record(data)
    normalized["arquivo_ficha"] = str(source.resolve())
    normalized["gerado_por_doc_rrt_assistente"] = generated_by_assistant
    return normalized


def activities_from_form(form: Any, fluxo: str) -> List[Dict[str, str]]:
    if fluxo == "projeto":
        sources = [("projeto", getattr(form, "projeto_atividades", []))]
    elif fluxo == "execucao":
        sources = [("execucao", getattr(form, "execucao_atividades", []))]
    else:
        sources = [
            ("projeto", getattr(form, "projeto_atividades", [])),
            ("execucao", getattr(form, "execucao_atividades", [])),
        ]
    result: List[Dict[str, str]] = []
    for group, activities in sources:
        for item in activities:
            result.append(
                {
                    "grupo": group,
                    "codigo": str(getattr(item, "code", "")),
                    "quantidade": str(getattr(item, "quantity", "")),
                    "unidade": str(getattr(item, "unit", "")),
                }
            )
    return result


def _next_version(prefix: str, directories: Iterable[Optional[Path]]) -> int:
    pattern = re.compile(rf"^{re.escape(prefix)}__v(\d+)\.txt$", re.I)
    found = 0
    for directory in directories:
        if not directory or not directory.is_dir():
            continue
        for path in directory.glob(f"{prefix}__v*.txt"):
            match = pattern.match(path.name)
            if match:
                found = max(found, int(match.group(1)))
    return found + 1


def save_versioned_record(
    record: Mapping[str, Any],
    *,
    central_dir: Path,
    filename_prefix: str,
    client_dir: Optional[Path] = None,
) -> Dict[str, str]:
    central_dir.mkdir(parents=True, exist_ok=True)
    safe_prefix = _sanitize(filename_prefix)
    version = _next_version(safe_prefix, [central_dir, client_dir])
    data = dict(record)
    data["versao"] = version
    filename = f"{safe_prefix}__v{version:02d}.txt"
    central = central_dir / filename
    central.write_text(render_record(data), encoding="utf-8")
    result = {"rrt_txt_central": str(central.resolve()), "rrt_txt_cliente": "", "erro_copia_txt_cliente": ""}
    if client_dir is None:
        return result
    try:
        if not client_dir.is_dir():
            raise FileNotFoundError(f"Pasta original indisponivel: {client_dir}")
        client = client_dir / filename
        if client.exists():
            raise FileExistsError(f"Ficha ja existe na pasta do cliente: {client}")
        shutil.copy2(central, client)
        result["rrt_txt_cliente"] = str(client.resolve())
    except Exception as exc:
        result["erro_copia_txt_cliente"] = str(exc)
    return result


def save_emission_record(convertido: Any, item: Any, form: Any, central_dir: Path) -> Dict[str, str]:
    numero = _single_line(getattr(item, "numero_rrt", ""))
    if not numero:
        return {
            "rrt_txt_central": "",
            "rrt_txt_cliente": "",
            "erro_copia_txt_cliente": "Numero da RRT nao foi capturado; ficha TXT nao foi criada.",
        }
    original_path = Path(str(getattr(convertido, "original_path", "") or ""))
    client_dir = original_path.resolve().parent if str(original_path) else None
    fluxo = _single_line(getattr(item, "tipo_fluxo", ""))
    stem = _sanitize(str(getattr(convertido, "original_stem", "") or original_path.stem or "formulario"))
    record = {
        "numero_rrt": numero,
        "modalidade": _single_line(getattr(form, "tipo_rrt", "")),
        "fluxo": fluxo,
        "formulario_id": _single_line(getattr(convertido, "formulario_id", "")),
        "formulario_original": _single_line(getattr(convertido, "original_path", "")),
        "capturado_em": _now(),
        "origem_dados": "emissao_portal_siccau",
        "completude": "completa",
        "descricao_servico": str(getattr(form, "descricao_servico", "") or ""),
        "atividades": activities_from_form(form, fluxo),
        "boleto_pdf_central": _single_line(getattr(item, "pdf_central", "")),
        "boleto_pdf_cliente": _single_line(getattr(item, "pdf_pasta_cliente", "")),
        "linha_digitavel": _single_line(getattr(item, "linha_digitavel", "")),
    }
    return save_versioned_record(
        record,
        central_dir=central_dir,
        client_dir=client_dir,
        filename_prefix=f"{stem}__{_sanitize(fluxo)}__rrt__{_sanitize(numero)}",
    )


def save_snapshot_record(
    snapshot: Mapping[str, Any],
    *,
    central_dir: Path,
    client_dir: Optional[Path] = None,
) -> Dict[str, str]:
    numero = _single_line(snapshot.get("numero_rrt", ""))
    if not numero:
        raise ValueError("Numero da RRT ausente; snapshot TXT nao foi criado.")
    fields = snapshot.get("fields", {})
    if not isinstance(fields, Mapping):
        fields = {}
    record = {
        "numero_rrt": numero,
        "modalidade": snapshot.get("modalidade", ""),
        "fluxo": snapshot.get("fluxo", ""),
        "capturado_em": snapshot.get("captured_at", "") or _now(),
        "origem_dados": snapshot.get("origem_dados", "") or "consulta_detalhamento_siccau",
        "completude": snapshot.get("completude", "parcial"),
        "descricao_servico": fields.get("descricao_servico", ""),
        "atividades": snapshot.get("atividades", []),
        "snapshot_hash": snapshot.get("snapshot_hash", ""),
    }
    return save_versioned_record(
        record,
        central_dir=central_dir,
        client_dir=client_dir,
        filename_prefix=f"rrt_{_sanitize(numero)}__snapshot",
    )
