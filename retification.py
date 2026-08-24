# -*- coding: utf-8 -*-
"""Normative validation helpers for safe RRT retification."""
from __future__ import annotations

import hashlib
import json
from decimal import Decimal, InvalidOperation
from typing import Any, Dict, List, Mapping, Sequence, Tuple


EDITABLE_FIELDS = {
    "valor_contrato",
    "valor_honorarios",
    "contratante",
    "obra_cep",
    "obra_tipo_logradouro",
    "obra_logradouro",
    "obra_numero",
    "obra_complemento",
    "obra_bairro",
    "obra_cidade",
    "previsao_termino",
    "atividades",
    "quantitativos",
    "descricao_objeto",
    "empresa_contratada_incluir",
}

BLOCKED_FIELDS = {
    "modalidade",
    "data_inicio",
    "obra_uf",
    "municipio_rrt_social",
    "empresa_contratada_excluir",
    "empresa_contratada_substituir",
}


def _single_line(value: Any) -> str:
    return " ".join(str(value or "").split())


def _quantity(value: Any) -> str:
    text = _single_line(value).replace(" ", "")
    if not text:
        return ""
    try:
        number = Decimal(text.replace(".", "").replace(",", ".") if "," in text else text)
        normalized = format(number.normalize(), "f")
        return normalized.rstrip("0").rstrip(".") if "." in normalized else normalized
    except InvalidOperation:
        return text.lower()


def _unit(value: Any) -> str:
    text = _single_line(value).lower().replace(" ", "")
    aliases = {
        "m2": "m2",
        "m²": "m2",
        "metroquadrado": "m2",
        "metrosquadrados": "m2",
        "und": "un",
        "unidade": "un",
        "kva": "kva",
    }
    return aliases.get(text, text)


def normalize_activity(value: Mapping[str, Any]) -> Dict[str, str]:
    return {
        "grupo": _single_line(value.get("grupo", "")).lower(),
        "codigo": _single_line(value.get("codigo", "")),
        "quantidade": _quantity(value.get("quantidade", "")),
        "unidade": _unit(value.get("unidade", "")),
    }


def indexed_activities(items: Sequence[Mapping[str, Any]]) -> Dict[Tuple[str, str, int], Dict[str, str]]:
    indexed: Dict[Tuple[str, str, int], Dict[str, str]] = {}
    occurrences: Dict[Tuple[str, str], int] = {}
    for raw in items:
        item = normalize_activity(raw)
        base = (item["grupo"], item["codigo"])
        occurrence = occurrences.get(base, 0) + 1
        occurrences[base] = occurrence
        indexed[(base[0], base[1], occurrence)] = item
    return indexed


def activity_diff(
    current: Sequence[Mapping[str, Any]],
    desired: Sequence[Mapping[str, Any]],
) -> Dict[str, List[Dict[str, Any]]]:
    before = indexed_activities(current)
    after = indexed_activities(desired)
    remove: List[Dict[str, Any]] = []
    add: List[Dict[str, Any]] = []
    unchanged: List[Dict[str, Any]] = []
    for index, key in enumerate(before):
        current_item = before[key]
        desired_item = after.get(key)
        if desired_item != current_item:
            remove.append({"index": index, "key": key, "activity": current_item})
    for key, desired_item in after.items():
        current_item = before.get(key)
        if current_item != desired_item:
            add.append({"key": key, "activity": desired_item})
        else:
            unchanged.append({"key": key, "activity": desired_item})
    return {"remove": remove, "add": add, "unchanged": unchanged}


def validate_activity_change(
    current: Sequence[Mapping[str, Any]],
    desired: Sequence[Mapping[str, Any]],
) -> Dict[str, List[Dict[str, Any]]]:
    if not desired:
        raise ValueError("A retificacao deve manter ao menos uma atividade.")
    normalized_current = list(indexed_activities(current).values())
    normalized_desired = list(indexed_activities(desired).values())
    current_groups = {item["grupo"] for item in normalized_current if item["grupo"]}
    desired_groups = {item["grupo"] for item in normalized_desired if item["grupo"]}
    if current_groups != desired_groups:
        raise ValueError(
            "A retificacao nao pode alterar o grupo inicial de atividades "
            f"({', '.join(sorted(current_groups)) or 'nenhum'} -> {', '.join(sorted(desired_groups)) or 'nenhum'})."
        )
    for item in normalized_desired:
        if item["grupo"] not in {"projeto", "execucao"}:
            raise ValueError(f"Grupo de atividade nao homologado: {item['grupo'] or '(vazio)'}.")
        if not item["codigo"]:
            raise ValueError("Existe atividade sem codigo.")
        if not item["quantidade"] or not item["unidade"]:
            raise ValueError(f"Informe quantidade e unidade para a atividade {item['codigo']}.")
    return activity_diff(current, desired)


def retification_record_hash(record: Mapping[str, Any]) -> str:
    activities = record.get("atividades", [])
    if not isinstance(activities, list):
        activities = []
    stable = {
        "descricao_servico": _single_line(record.get("descricao_servico", "")),
        "atividades": [
            normalize_activity(item)
            for item in activities
            if isinstance(item, Mapping)
        ],
    }
    raw = json.dumps(stable, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def snapshot_hash(snapshot: Mapping[str, Any]) -> str:
    stable = {
        "numero_rrt": snapshot.get("numero_rrt", ""),
        "modalidade": snapshot.get("modalidade", ""),
        "status": snapshot.get("status", ""),
        "retificacoes": int(snapshot.get("retificacoes", 0) or 0),
        "fields": snapshot.get("fields", {}),
    }
    raw = json.dumps(stable, ensure_ascii=False, sort_keys=True, separators=(",", ":"), default=str)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def validate_proposal(proposal: Mapping[str, Any], current_snapshot: Mapping[str, Any]) -> Dict[str, str]:
    if not current_snapshot.get("homologated"):
        raise ValueError("A tela desta modalidade ainda nao foi homologada para retificacao automatica.")
    if str(current_snapshot.get("status", "")).lower() in {"baixada", "baixa", "encerrada"}:
        raise ValueError("RRT baixada nao pode ser retificada automaticamente.")
    if int(current_snapshot.get("retificacoes", 0) or 0) >= 10:
        raise ValueError("O limite de 10 retificacoes do RRT inicial foi atingido.")
    if str(proposal.get("snapshot_hash", "")) != snapshot_hash(current_snapshot):
        raise ValueError("A RRT mudou desde a consulta. Consulte novamente antes de retificar.")
    justification = str(proposal.get("justificativa", "")).strip()
    if not justification:
        raise ValueError("A justificativa da retificacao e obrigatoria.")
    changes = proposal.get("changes", {})
    if not isinstance(changes, Mapping) or not changes:
        raise ValueError("Informe ao menos uma alteracao para retificar.")
    blocked = sorted(str(key) for key in changes if str(key) in BLOCKED_FIELDS)
    unknown = sorted(str(key) for key in changes if str(key) not in EDITABLE_FIELDS and str(key) not in BLOCKED_FIELDS)
    if blocked:
        raise ValueError("Campos bloqueados pela norma: " + ", ".join(blocked))
    if unknown:
        raise ValueError("Campos nao homologados para retificacao: " + ", ".join(unknown))
    return {str(key): str(value) for key, value in changes.items()}
