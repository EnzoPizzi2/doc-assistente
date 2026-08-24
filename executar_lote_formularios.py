# -*- coding: utf-8 -*-
"""Executa várias RRTs a partir dos formulários Word da pasta 'entrada de formularios'.

Fluxo:
  1. converte os .docx em TXT numerados;
  2. imprime quantos mínimos e simples foram encontrados;
  3. executa primeiro todos os mínimos;
  4. executa depois todos os simples;
  5. grava cada saída em uma subpasta própria.
"""
from __future__ import annotations

import copy
import hashlib
import json
import os
import shutil
import sys
import time
from dataclasses import asdict
from getpass import getpass
from pathlib import Path
from typing import Dict, List

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    sys.stderr.reconfigure(encoding="utf-8", errors="backslashreplace")
except Exception:
    pass

import automacao_rrt_cau_definitiva as rrt
from app_runtime import app_browser_dir, app_output_dir, runtime_integrity_issues
from converter_lote_formularios import Convertido, converter_todos, imprimir_resumo, BASE_DIR
from history_store import find_blocking, fingerprint, finish_operation, start_operation, update_result_json
from rrt_records import save_emission_record, save_snapshot_record

SAIDA_BASE = app_output_dir()
SAIDA_MIN = SAIDA_BASE / "saida_minima"
SAIDA_SIMP = SAIDA_BASE / "saida_saida_simples"


def safe_getpass(prompt: str) -> str:
    try:
        return getpass(prompt)
    except Exception:
        return input(prompt)


def read_credentials() -> tuple[str, str]:
    cpf = os.environ.pop("RRT_CAU_LOGIN", "").strip()
    senha = os.environ.pop("RRT_CAU_SENHA", "").strip()
    if cpf and senha:
        return cpf, senha

    if not cpf:
        cpf = input("CPF/login do arquiteto: ").strip()
    if not senha:
        senha = safe_getpass("Senha do arquiteto: ").strip()
    return cpf, senha


def load_activity_overrides(path: str) -> Dict[str, Dict[str, str]]:
    if not path:
        return {}
    data = json.loads(Path(path).read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict):
        raise ValueError("Arquivo de overrides de atividades deve conter um objeto JSON.")
    result: Dict[str, Dict[str, str]] = {}
    for nome_base, values in data.items():
        if not isinstance(values, dict):
            continue
        result[str(nome_base)] = {str(k): str(v) for k, v in values.items()}
    return result


def _split_filter_values(value: str) -> set[str]:
    return {item.strip().lower() for item in str(value or "").split(",") if item.strip()}


def _matches_form_filter(convertido: Convertido, form_ids: set[str], origins: set[str]) -> bool:
    if not form_ids and not origins:
        return True
    converted_values = {
        str(convertido.formulario_id or "").lower(),
        str(convertido.nome_base or "").lower(),
        str(convertido.origem or "").lower(),
        str(convertido.original_path or "").lower(),
    }
    if form_ids and converted_values.intersection(form_ids):
        return True
    if origins:
        origin_path = str(convertido.original_path or convertido.origem or "").lower()
        origin_name = Path(origin_path).name.lower() if origin_path else ""
        origin_stem = Path(origin_path).stem.lower() if origin_path else ""
        if origin_path in origins or origin_name in origins or origin_stem in origins:
            return True
    return False


def overrides_for(convertido: Convertido, overrides: Dict[str, Dict[str, str]]) -> Dict[str, str]:
    if not overrides:
        return {}
    origem_name = Path(convertido.origem).name
    origem_stem = Path(convertido.origem).stem
    for key in (convertido.formulario_id, convertido.nome_base, convertido.origem, origem_name, origem_stem):
        if key in overrides:
            return overrides[key]
    return {}


def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _artifact_stem(convertido: Convertido) -> str:
    return rrt.sanitize_filename(convertido.original_stem or Path(convertido.origem).stem)


def _artifact_dir(convertido: Convertido) -> str:
    suffix = convertido.formulario_id[:8] if convertido.formulario_id else convertido.nome_base
    return f"{_artifact_stem(convertido)}__{rrt.sanitize_filename(suffix)}"


def _emission_fingerprint(convertido: Convertido, form, fluxo: str) -> str:
    internal = Path(convertido.origem)
    if not internal.is_absolute():
        internal = BASE_DIR / internal
    return fingerprint(
        {
            "tipo_operacao": "emissao",
            "formulario_id": convertido.formulario_id,
            "word_sha256": _file_sha256(internal),
            "fluxo": fluxo,
            "form": asdict(form),
        }
    )


def _organize_boleto(convertido: Convertido, item, out_dir: Path) -> None:
    if not item.boleto_pdf:
        return
    source = Path(item.boleto_pdf)
    if not source.is_file():
        item.erro_copia_cliente = f"PDF informado pelo portal nao foi encontrado: {source}"
        return
    timestamp = time.strftime("%Y%m%d_%H%M%S")
    filename = f"{_artifact_stem(convertido)}__{rrt.sanitize_filename(item.tipo_fluxo)}__boleto__{timestamp}.pdf"
    central = rrt.unique_path(out_dir / filename)
    if source.resolve() != central.resolve():
        shutil.move(str(source), str(central))
    item.boleto_pdf = str(central)
    item.pdf_central = str(central)
    try:
        original_dir = Path(convertido.original_path).resolve().parent
        if not original_dir.is_dir():
            raise FileNotFoundError(f"Pasta original indisponivel: {original_dir}")
        client_copy = rrt.unique_path(original_dir / filename)
        shutil.copy2(central, client_copy)
        item.pdf_pasta_cliente = str(client_copy)
    except Exception as exc:
        item.erro_copia_cliente = str(exc)
        print(f"AVISO: boleto central preservado, mas nao consegui copiar para a pasta do cliente: {exc}")


def _organize_rrt_txt(convertido: Convertido, item, form, out_dir: Path) -> None:
    saved = save_emission_record(convertido, item, form, out_dir)
    item.rrt_txt_central = saved.get("rrt_txt_central", "")
    item.rrt_txt_cliente = saved.get("rrt_txt_cliente", "")
    item.erro_copia_txt_cliente = saved.get("erro_copia_txt_cliente", "")
    if item.erro_copia_txt_cliente:
        print(f"AVISO: {item.erro_copia_txt_cliente}")


def is_yes(value: str) -> bool:
    return str(value).strip().lower() in {"sim", "s", "yes", "true", "1"}


def is_activity_choice_key(key: str, prefix: str) -> bool:
    if not key.startswith(f"{prefix}_"):
        return False
    return not key.endswith(("_quantidade", "_unidade"))


def apply_activity_overrides(raw: Dict[str, str], overrides: Dict[str, str] | None = None) -> Dict[str, str]:
    if not overrides:
        return raw
    clean = {str(k): str(v) for k, v in overrides.items()}
    raw.update(clean)
    for prefix in ("projeto", "execucao"):
        selected = any(is_activity_choice_key(k, prefix) and is_yes(v) for k, v in clean.items())
        if selected:
            raw[prefix] = "sim"
        elif prefix in clean:
            raw[prefix] = clean[prefix]
    return raw


def parse_raw_with_overrides(txt_path: Path, overrides: Dict[str, str] | None = None) -> Dict[str, str]:
    raw = rrt.parse_txt(txt_path)
    return apply_activity_overrides(raw, overrides)




def validar_txt_convertido(txt_path: Path, overrides: Dict[str, str] | None = None):
    raw = parse_raw_with_overrides(txt_path, overrides)
    form = rrt.build_form(raw)
    rrt.print_plan(form)
    return form


def executar_txt(
    pw,
    convertido: Convertido,
    cpf: str,
    senha: str,
    timeout: int,
    oculto: bool,
    fluxo_filtro: str = "",
    activity_overrides: Dict[str, Dict[str, str]] | None = None,
) -> Dict:
    txt_path = BASE_DIR / convertido.txt
    if convertido.tipo == "minimo":
        out_dir = SAIDA_MIN / _artifact_dir(convertido)
    else:
        out_dir = SAIDA_SIMP / _artifact_dir(convertido)
    out_dir.mkdir(parents=True, exist_ok=True)

    # A automação original usa a variável global OUT_DIR. Aqui só redirecionamos
    # a saída antes de executar cada formulário, sem alterar a lógica do fluxo.
    rrt.OUT_DIR = out_dir
    rrt.OUT_DIR.mkdir(parents=True, exist_ok=True)

    raw = parse_raw_with_overrides(txt_path, overrides_for(convertido, activity_overrides or {}))
    form = rrt.build_form(raw)
    plan = rrt.build_execution_plan(form)
    if fluxo_filtro:
        plan = [fluxo for fluxo in plan if fluxo == fluxo_filtro]
        if not plan:
            raise RuntimeError(f"O formulário {convertido.nome_base} não possui o fluxo '{fluxo_filtro}'.")

    print("\n" + "=" * 70)
    print(f"Executando {convertido.nome_base} ({convertido.tipo})")
    print(f"Origem: {convertido.origem}")
    print(f"TXT:    {txt_path}")
    print(f"Saída:  {out_dir}")
    print(f"Fluxos: {', '.join(plan)}")
    print("=" * 70)

    resultados = []
    history_ids: List[int] = []
    bot = rrt.CaurrtBot(pw, headless=False, oculto=oculto, flow_timeout_min=timeout)
    try:
        for fluxo in plan:
            print(f"PROGRESSO: login/sessao -> formulario -> atividades -> conclusao -> boleto -> TXT | fluxo={fluxo}")
            operation_fingerprint = _emission_fingerprint(convertido, form, fluxo)
            blocking = find_blocking(operation_fingerprint)
            if blocking:
                raise RuntimeError(
                    "Execucao bloqueada para evitar duplicidade. "
                    f"Ja existe operacao #{blocking['id']} com status '{blocking['status']}' "
                    f"para {convertido.original_stem or convertido.nome_base} / {fluxo}. "
                    "Confira o Historico antes de tentar novamente."
                )
            history_id = start_operation(
                tipo_operacao="emissao",
                operation_fingerprint=operation_fingerprint,
                formulario_id=convertido.formulario_id,
                origem=convertido.original_path or convertido.origem,
                modalidade=convertido.tipo,
                fluxo=fluxo,
            )
            history_ids.append(history_id)
            try:
                item = bot.emitir_fluxo(cpf, senha, copy.deepcopy(form), fluxo)
                _organize_boleto(convertido, item, out_dir)
                if item.sucesso:
                    _organize_rrt_txt(convertido, item, form, out_dir)
                resultados.append(item)
                if item.sucesso:
                    status = "completed"
                elif item.submission_started:
                    status = "uncertain"
                else:
                    status = "failed_before_submit"
                finish_operation(
                    history_id,
                    status=status,
                    numero_rrt=item.numero_rrt,
                    erro="" if item.sucesso else item.mensagem,
                    artifacts={
                        "pdf_central": item.pdf_central,
                        "pdf_pasta_cliente": item.pdf_pasta_cliente,
                        "erro_copia_cliente": item.erro_copia_cliente,
                        "debug_path": item.debug_path,
                        "rrt_txt_central": item.rrt_txt_central,
                        "rrt_txt_cliente": item.rrt_txt_cliente,
                        "erro_copia_txt_cliente": item.erro_copia_txt_cliente,
                    },
                )
            except Exception as exc:
                finish_operation(
                    history_id,
                    status="uncertain" if bool(getattr(bot, "_submission_started", False)) else "failed_before_submit",
                    erro=str(exc),
                    artifacts={"debug_path": getattr(bot, "_last_debug_path", "")},
                )
                raise
    finally:
        bot.close()

    result_json = rrt.save_result(txt_path, resultados, form)
    update_result_json(history_ids, str(result_json))
    ok = all(i.sucesso for i in resultados)
    return {
        "nome_base": convertido.nome_base,
        "tipo": convertido.tipo,
        "origem": convertido.origem,
        "formulario_id": convertido.formulario_id,
        "original_path": convertido.original_path,
        "original_stem": convertido.original_stem,
        "txt": convertido.txt,
        "saida": str(out_dir),
        "resultado_json": str(result_json),
        "sucesso": ok,
        "itens": [
            {
                "tipo_fluxo": i.tipo_fluxo,
                "sucesso": i.sucesso,
                "mensagem": i.mensagem,
                "boleto_pdf": i.boleto_pdf,
                "pdf_central": i.pdf_central,
                "pdf_pasta_cliente": i.pdf_pasta_cliente,
                "erro_copia_cliente": i.erro_copia_cliente,
                "numero_rrt": i.numero_rrt,
                "submission_started": i.submission_started,
                "linha_digitavel": i.linha_digitavel,
                "codigo_barras": i.codigo_barras,
                "debug_path": i.debug_path,
                "rrt_txt_central": i.rrt_txt_central,
                "rrt_txt_cliente": i.rrt_txt_cliente,
                "erro_copia_txt_cliente": i.erro_copia_txt_cliente,
            }
            for i in resultados
        ],
    }


def executar_minimas(
    pw,
    minimos: List[Convertido],
    cpf: str,
    senha: str,
    timeout: int,
    oculto: bool,
    fluxo_filtro: str = "",
    activity_overrides: Dict[str, Dict[str, str]] | None = None,
) -> List[Dict]:
    print(f"\n===== EXECUTANDO RRTs MÍNIMAS: {len(minimos)} =====")
    resultados: List[Dict] = []
    for c in minimos:
        resultados.append(executar_txt(pw, c, cpf, senha, timeout, oculto, fluxo_filtro, activity_overrides))
    return resultados


def executar_simples(
    pw,
    simples: List[Convertido],
    cpf: str,
    senha: str,
    timeout: int,
    oculto: bool,
    fluxo_filtro: str = "",
    activity_overrides: Dict[str, Dict[str, str]] | None = None,
) -> List[Dict]:
    print(f"\n===== EXECUTANDO RRTs SIMPLES: {len(simples)} =====")
    resultados: List[Dict] = []
    for c in simples:
        resultados.append(executar_txt(pw, c, cpf, senha, timeout, oculto, fluxo_filtro, activity_overrides))
    return resultados


def salvar_resumo_lote(resultados: List[Dict]) -> Path:
    SAIDA_BASE.mkdir(exist_ok=True)
    path = SAIDA_BASE / f"resultado_lote_{time.strftime('%Y%m%d_%H%M%S')}.json"
    payload = {
        "sucesso": all(r.get("sucesso") for r in resultados) if resultados else False,
        "total": len(resultados),
        "total_minimos": sum(1 for r in resultados if r.get("tipo") == "minimo"),
        "total_simples": sum(1 for r in resultados if r.get("tipo") == "simples"),
        "resultados": resultados,
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def salvar_json_saida(prefix: str, payload: Dict) -> Path:
    SAIDA_BASE.mkdir(exist_ok=True)
    path = SAIDA_BASE / f"{prefix}_{time.strftime('%Y%m%d_%H%M%S')}.json"
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def copiar_resultado_retificacao_cliente(proposal: Dict, result: Dict, result_path: Path) -> None:
    folder_value = str(proposal.get("client_folder", "")).strip()
    if not folder_value:
        return
    try:
        folder = Path(folder_value).resolve()
        if not folder.is_dir():
            raise FileNotFoundError(f"Pasta do cliente indisponivel: {folder}")
        copied: Dict[str, str] = {}
        json_copy = rrt.unique_path(folder / result_path.name)
        shutil.copy2(result_path, json_copy)
        copied["resultado_json"] = str(json_copy)
        for key in ("debug_path", "comprovante_pdf"):
            value = str(result.get(key, "")).strip()
            if value and Path(value).is_file():
                destination = rrt.unique_path(folder / Path(value).name)
                shutil.copy2(value, destination)
                copied[key] = str(destination)
        result["copias_pasta_cliente"] = copied
    except Exception as exc:
        result["erro_copia_cliente"] = str(exc)


def consultar_retificacao_cli(numero_rrt: str, timeout: int, visivel: bool, client_folder: str = "") -> int:
    cpf, senha = read_credentials()
    if not cpf or not senha:
        print("CPF/login e senha sao obrigatorios.")
        return 3
    with rrt.sync_playwright() as pw:
        bot = rrt.CaurrtBot(pw, headless=False, oculto=not visivel, flow_timeout_min=timeout)
        try:
            snapshot = bot.consultar_retificacao(cpf, senha, numero_rrt)
        finally:
            bot.close()
    folder = Path(client_folder).resolve() if str(client_folder).strip() else None
    snapshot.update(
        save_snapshot_record(
            snapshot,
            central_dir=SAIDA_BASE / "Fichas RRT",
            client_dir=folder,
        )
    )
    path = salvar_json_saida("retificacao_consulta", snapshot)
    history_id = start_operation(
        tipo_operacao="consulta_retificacao",
        operation_fingerprint=fingerprint(
            {
                "tipo_operacao": "consulta_retificacao",
                "numero_rrt": numero_rrt,
                "snapshot_hash": snapshot.get("snapshot_hash", ""),
                "captured_at": snapshot.get("captured_at", ""),
            }
        ),
        origem=str(folder or ""),
        numero_rrt=numero_rrt,
        modalidade=str(snapshot.get("modalidade", "")),
        fluxo="detalhamento",
    )
    finish_operation(
        history_id,
        status="completed",
        numero_rrt=numero_rrt,
        resultado_json=str(path),
        artifacts={
            "rrt_txt_central": snapshot.get("rrt_txt_central", ""),
            "rrt_txt_cliente": snapshot.get("rrt_txt_cliente", ""),
            "erro_copia_txt_cliente": snapshot.get("erro_copia_txt_cliente", ""),
            "debug_path": snapshot.get("debug_path", {}),
        },
    )
    print(f"RETIFICATION_CONSULTATION_JSON={path}")
    if not snapshot.get("homologated"):
        print("A tela foi consultada, mas ainda nao esta homologada para envio automatico.")
    return 0


def consultar_aprovacao_cli(numero_rrt: str, timeout: int, visivel: bool) -> int:
    cpf, senha = read_credentials()
    if not cpf or not senha:
        print("CPF/login e senha sao obrigatorios.")
        return 3
    with rrt.sync_playwright() as pw:
        bot = rrt.CaurrtBot(pw, headless=False, oculto=not visivel, flow_timeout_min=timeout)
        try:
            snapshot = bot.consultar_aprovacao(cpf, senha, numero_rrt)
        finally:
            bot.close()
    path = salvar_json_saida("consulta_rrt_definitiva", snapshot)
    history_id = start_operation(
        tipo_operacao="consulta_rrt_definitiva",
        operation_fingerprint=fingerprint(
            {
                "tipo_operacao": "consulta_rrt_definitiva",
                "numero_rrt": numero_rrt,
                "captured_at": snapshot.get("captured_at", ""),
            }
        ),
        numero_rrt=numero_rrt,
        modalidade=str(snapshot.get("modalidade", "")),
        fluxo="detalhamento",
    )
    finish_operation(
        history_id,
        status="completed",
        numero_rrt=numero_rrt,
        resultado_json=str(path),
        artifacts={"debug_path": snapshot.get("debug_path", {})},
    )
    print(f"APPROVAL_CONSULTATION_JSON={path}")
    print(f"APPROVAL_STATE={snapshot.get('approval_state', 'indeterminada')}")
    return 0


def baixar_rrt_aprovada_cli(numero_rrt: str, destino_pdf: str, timeout: int, visivel: bool) -> int:
    destination = Path(destino_pdf).expanduser().resolve()
    if destination.suffix.lower() != ".pdf":
        destination = destination.with_suffix(".pdf")
    cpf, senha = read_credentials()
    if not cpf or not senha:
        print("CPF/login e senha sao obrigatorios.")
        return 3
    with rrt.sync_playwright() as pw:
        bot = rrt.CaurrtBot(pw, headless=False, oculto=not visivel, flow_timeout_min=timeout)
        try:
            result = bot.baixar_rrt_aprovada(cpf, senha, numero_rrt, destination)
        finally:
            bot.close()
    path = salvar_json_saida("download_rrt_aprovada", result)
    history_id = start_operation(
        tipo_operacao="download_rrt_aprovada",
        operation_fingerprint=fingerprint(
            {
                "tipo_operacao": "download_rrt_aprovada",
                "numero_rrt": numero_rrt,
                "pdf_path": result.get("pdf_path", ""),
                "captured_at": result.get("captured_at", ""),
            }
        ),
        origem=str(destination.parent),
        numero_rrt=numero_rrt,
        modalidade=str(result.get("modalidade", "")),
        fluxo="pdf_rrt",
    )
    finish_operation(
        history_id,
        status="completed",
        numero_rrt=numero_rrt,
        resultado_json=str(path),
        artifacts={
            "pdf_central": result.get("pdf_path", ""),
            "debug_path": result.get("debug_path", {}),
        },
    )
    print(f"APPROVED_RRT_PDF_JSON={path}")
    print(f"APPROVED_RRT_PDF={result.get('pdf_path', '')}")
    return 0


def inspecionar_retificacao_cli(
    numero_rrt: str,
    parar_em: str,
    timeout: int,
    visivel: bool,
    client_folder: str = "",
) -> int:
    cpf, senha = read_credentials()
    if not cpf or not senha:
        print("CPF/login e senha sao obrigatorios.")
        return 3
    with rrt.sync_playwright() as pw:
        bot = rrt.CaurrtBot(pw, headless=False, oculto=not visivel, flow_timeout_min=timeout)
        try:
            snapshot = bot.inspecionar_retificacao(cpf, senha, numero_rrt, parar_em=parar_em)
        finally:
            bot.close()
    folder = Path(client_folder).resolve() if str(client_folder).strip() else None
    snapshot.update(
        save_snapshot_record(
            snapshot,
            central_dir=SAIDA_BASE / "Fichas RRT",
            client_dir=folder,
        )
    )
    path = salvar_json_saida("retificacao_inspecao", snapshot)
    history_id = start_operation(
        tipo_operacao="inspecao_retificacao",
        operation_fingerprint=fingerprint(
            {
                "tipo_operacao": "inspecao_retificacao",
                "numero_rrt": numero_rrt,
                "parar_em": parar_em,
                "snapshot_hash": snapshot.get("snapshot_hash", ""),
                "captured_at": snapshot.get("captured_at", ""),
            }
        ),
        origem=str(folder or ""),
        numero_rrt=numero_rrt,
        modalidade=str(snapshot.get("modalidade", "")),
        fluxo=parar_em,
    )
    finish_operation(
        history_id,
        status="completed" if str(snapshot.get("completude", "")).lower() == "completa" else "partial",
        numero_rrt=numero_rrt,
        resultado_json=str(path),
        artifacts={
            "rrt_txt_central": snapshot.get("rrt_txt_central", ""),
            "rrt_txt_cliente": snapshot.get("rrt_txt_cliente", ""),
            "erro_copia_txt_cliente": snapshot.get("erro_copia_txt_cliente", ""),
            "debug_path": snapshot.get("debug_path", {}),
            "cancel_status": snapshot.get("cancel_status", ""),
        },
    )
    print(f"RETIFICATION_INSPECTION_JSON={path}")
    print(f"Ficha TXT: {snapshot.get('rrt_txt_central', '')}")
    if snapshot.get("capture_warnings"):
        print(f"Avisos da leitura: {snapshot.get('capture_warnings')}")
    return 0


def executar_retificacao_cli(proposal_path: str, timeout: int, visivel: bool, parar_antes_confirmar: bool) -> int:
    proposal = json.loads(Path(proposal_path).read_text(encoding="utf-8"))
    if not isinstance(proposal, dict):
        raise ValueError("Arquivo de proposta de retificacao deve conter um objeto JSON.")
    numero_rrt = str(proposal.get("numero_rrt", ""))
    operation_fingerprint = fingerprint(
        {
            "tipo_operacao": "retificacao",
            "numero_rrt": numero_rrt,
            "snapshot_hash": proposal.get("snapshot_hash", ""),
            "desired": proposal.get("desired", {}),
            "diff": proposal.get("diff", []),
            "justificativa": proposal.get("justificativa", ""),
        }
    )
    blocking = find_blocking(operation_fingerprint)
    if blocking:
        raise RuntimeError(
            f"Retificacao bloqueada para evitar reenvio. Operacao #{blocking['id']} ja possui status '{blocking['status']}'."
        )
    history_id = start_operation(
        tipo_operacao="retificacao",
        operation_fingerprint=operation_fingerprint,
        origem=str(proposal.get("client_folder", "")),
        numero_rrt=numero_rrt,
        modalidade=str(proposal.get("modalidade", "")),
        fluxo="retificacao",
    )
    cpf, senha = read_credentials()
    if not cpf or not senha:
        finish_operation(history_id, status="failed_before_submit", erro="CPF/login e senha sao obrigatorios.")
        print("CPF/login e senha sao obrigatorios.")
        return 3
    try:
        bot = None
        with rrt.sync_playwright() as pw:
            bot = rrt.CaurrtBot(pw, headless=False, oculto=not visivel, flow_timeout_min=timeout)
            try:
                result = bot.executar_retificacao(
                    cpf,
                    senha,
                    proposal,
                    parar_antes_confirmar=parar_antes_confirmar,
                )
            finally:
                bot.close()
        path = salvar_json_saida("retificacao_resultado", result)
        if result.get("submitted"):
            folder_value = str(proposal.get("client_folder", "")).strip()
            folder = Path(folder_value).resolve() if folder_value else None
            result.update(
                save_snapshot_record(
                    result,
                    central_dir=SAIDA_BASE / "Fichas RRT",
                    client_dir=folder,
                )
            )
            path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        copiar_resultado_retificacao_cliente(proposal, result, path)
        path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        client_json = str(result.get("copias_pasta_cliente", {}).get("resultado_json", ""))
        if client_json:
            shutil.copy2(path, client_json)
        status = (
            "ready_before_confirmation"
            if not result.get("submitted")
            else ("completed" if result.get("confirmed") else "uncertain")
        )
        finish_operation(
            history_id,
            status=status,
            numero_rrt=numero_rrt,
            resultado_json=str(path),
            artifacts={
                "debug_path": result.get("debug_path", ""),
                "comprovante_pdf": result.get("comprovante_pdf", ""),
                "rrt_txt_central": result.get("rrt_txt_central", ""),
                "rrt_txt_cliente": result.get("rrt_txt_cliente", ""),
                "erro_copia_txt_cliente": result.get("erro_copia_txt_cliente", ""),
            },
        )
        print(f"RETIFICATION_RESULT_JSON={path}")
        return 0
    except Exception as exc:
        finish_operation(
            history_id,
            status="uncertain" if bool(getattr(bot, "_retification_submission_started", False)) else "failed_before_submit",
            numero_rrt=numero_rrt,
            erro=str(exc),
        )
        raise


def main() -> int:
    import argparse
    parser = argparse.ArgumentParser(description="Executa lote de RRTs a partir dos formulários Word.")
    parser.add_argument("--timeout", type=int, default=20, help="Timeout por fluxo, em minutos. Padrão: 20.")
    parser.add_argument("--visivel", action="store_true", help="Roda com navegador visível. Sem isso, usa o modo oculto híbrido que já funcionou.")
    parser.add_argument("--somente-preparar", action="store_true", help="Converte os Word e gera o manifesto, sem validar atividades nem abrir o portal.")
    parser.add_argument("--somente-converter", action="store_true", help="Converte e valida os TXT, mas não entra no portal.")
    parser.add_argument("--somente-minimas", action="store_true", help="Executa/valida apenas os formulários de RRT mínimo.")
    parser.add_argument("--somente-simples", action="store_true", help="Executa/valida apenas os formulários de RRT simples.")
    parser.add_argument("--fluxo", choices=["minimo", "projeto", "execucao"], default="", help="Executa apenas um fluxo específico dentro do formulário.")
    parser.add_argument("--formulario-ids", default="", help="Filtra formularios por id interno, separados por virgula.")
    parser.add_argument("--origens", default="", help="Filtra formularios por caminho/nome/stem de origem, separados por virgula.")
    parser.add_argument("--notify", action="store_true", help="Mostra pop-up local ao final. Desativado por padrão para não travar execução oculta.")
    parser.add_argument("--activity-overrides", default="", help="JSON com sobrescrita de atividades por nome_base/origem.")
    parser.add_argument("--atualizar-catalogo-atividades", action="store_true", help="Confirma o login no SICCAU e mantém o catálogo local sem iniciar RRT.")
    parser.add_argument("--consultar-retificacao", default="", metavar="NUMERO", help="Consulta uma RRT no SICCAU sem alterar dados.")
    parser.add_argument("--consultar-aprovacao", default="", metavar="NUMERO", help="Compatibilidade: consulta se a RRT ja foi registrada e esta apta a baixa.")
    parser.add_argument("--consultar-rrt-definitiva", default="", metavar="NUMERO", help="Consulta se a RRT ja e definitiva/registrada e apta a baixa.")
    parser.add_argument("--baixar-rrt-aprovada", default="", metavar="NUMERO", help="Baixa o PDF oficial de uma RRT aprovada.")
    parser.add_argument("--destino-rrt-pdf", default="", metavar="PDF", help="Caminho escolhido pelo usuario para salvar o PDF oficial da RRT.")
    parser.add_argument("--inspecionar-retificacao", default="", metavar="NUMERO", help="Abre uma etapa segura para homologacao futura, sem enviar retificacao.")
    parser.add_argument("--parar-em", choices=["detalhamento", "editor", "pre-requisito", "contrato", "atividades", "antes-confirmar"], default="detalhamento", help="Etapa de parada da inspecao segura de retificacao.")
    parser.add_argument("--pasta-cliente-retificacao", default="", metavar="PASTA", help="Copia a ficha TXT da consulta ao lado dos arquivos do cliente.")
    parser.add_argument("--executar-retificacao", default="", metavar="JSON", help="Aplica uma proposta JSON de retificacao validada.")
    parser.add_argument("--parar-antes-confirmar", action="store_true", help="Preenche a retificacao e para antes do envio final.")
    args = parser.parse_args()

    if args.somente_minimas and args.somente_simples:
        print("Use apenas um filtro: --somente-minimas ou --somente-simples.")
        return 2

    consulta_rrt_definitiva = args.consultar_rrt_definitiva or args.consultar_aprovacao
    opens_portal = args.atualizar_catalogo_atividades or bool(args.consultar_retificacao) or bool(consulta_rrt_definitiva) or bool(args.baixar_rrt_aprovada) or bool(args.inspecionar_retificacao) or bool(args.executar_retificacao) or not (args.somente_preparar or args.somente_converter)
    integrity_issues = runtime_integrity_issues(require_worker=False, require_browser=opens_portal)
    if integrity_issues:
        print("\nERRO NO PACOTE:")
        for issue in integrity_issues:
            print(f"- {issue}")
        return 2
    if getattr(sys, "frozen", False):
        os.environ.setdefault("PLAYWRIGHT_BROWSERS_PATH", str(app_browser_dir()))

    if args.consultar_retificacao:
        try:
            return consultar_retificacao_cli(args.consultar_retificacao, args.timeout, args.visivel, args.pasta_cliente_retificacao)
        except Exception as exc:
            print(f"\nERRO AO CONSULTAR RETIFICACAO: {exc}")
            return 2

    if consulta_rrt_definitiva:
        try:
            return consultar_aprovacao_cli(consulta_rrt_definitiva, args.timeout, args.visivel)
        except Exception as exc:
            print(f"\nERRO AO CONSULTAR RRT DEFINITIVA: {exc}")
            return 2

    if args.baixar_rrt_aprovada:
        if not args.destino_rrt_pdf:
            print("Informe --destino-rrt-pdf para salvar o PDF oficial.")
            return 2
        try:
            return baixar_rrt_aprovada_cli(args.baixar_rrt_aprovada, args.destino_rrt_pdf, args.timeout, args.visivel)
        except Exception as exc:
            print(f"\nERRO AO BAIXAR PDF DA RRT: {exc}")
            return 2

    if args.inspecionar_retificacao:
        try:
            return inspecionar_retificacao_cli(
                args.inspecionar_retificacao,
                args.parar_em,
                args.timeout,
                args.visivel,
                args.pasta_cliente_retificacao,
            )
        except Exception as exc:
            print(f"\nERRO AO INSPECIONAR RETIFICACAO: {exc}")
            return 2

    if args.executar_retificacao:
        try:
            return executar_retificacao_cli(args.executar_retificacao, args.timeout, args.visivel, args.parar_antes_confirmar)
        except Exception as exc:
            print(f"\nERRO AO EXECUTAR RETIFICACAO: {exc}")
            return 2

    if args.atualizar_catalogo_atividades:
        cpf, senha = read_credentials()
        if not cpf or not senha:
            print("CPF/login e senha são obrigatórios.")
            return 3
        try:
            path = rrt.atualizar_catalogo_atividades(cpf, senha, args.timeout, oculto=not args.visivel)
            print(f"Catálogo de atividades atualizado: {path}")
            return 0
        except Exception as exc:
            print(f"\nERRO AO ATUALIZAR CATÁLOGO: {exc}")
            return 2

    try:
        activity_overrides = load_activity_overrides(args.activity_overrides)
        if activity_overrides:
            print(f"Overrides de atividades: {args.activity_overrides}")
    except Exception as exc:
        print(f"\nERRO NOS OVERRIDES DE ATIVIDADES: {exc}")
        return 2

    try:
        convertidos = converter_todos(limpar=True)
        imprimir_resumo(convertidos)
    except Exception as exc:
        print(f"\nERRO NA CONVERSÃO: {exc}")
        return 2

    minimos = list(convertidos["minimo"])
    simples = list(convertidos["simples"])
    form_filter = _split_filter_values(args.formulario_ids)
    origin_filter = _split_filter_values(args.origens)
    if form_filter or origin_filter:
        minimos = [c for c in minimos if _matches_form_filter(c, form_filter, origin_filter)]
        simples = [c for c in simples if _matches_form_filter(c, form_filter, origin_filter)]
        print(
            "Filtro de formularios aplicado: "
            f"{len(minimos)} minimo(s), {len(simples)} simples."
        )
    if args.somente_minimas:
        simples = []
    if args.somente_simples:
        minimos = []

    todos = minimos + simples
    if not todos:
        print("Nenhum formulário válido para executar.")
        return 2

    if args.somente_preparar:
        print("\nConversão concluída. Confira os dados e atividades na interface antes de executar.")
        return 0

    print("\n===== VALIDAÇÃO DOS TXT CONVERTIDOS =====")
    try:
        for c in todos:
            print(f"\nValidando {c.nome_base}...")
            validar_txt_convertido(BASE_DIR / c.txt, overrides_for(c, activity_overrides))
    except Exception as exc:
        print(f"\nERRO NA VALIDAÇÃO: {exc}")
        return 2

    if args.somente_converter:
        print("\nConversão e validação concluídas. O portal não foi aberto.")
        return 0

    cpf, senha = read_credentials()
    if not cpf or not senha:
        print("CPF/login e senha são obrigatórios.")
        return 3

    oculto = not args.visivel
    resultados: List[Dict] = []

    with rrt.sync_playwright() as pw:
        # Ordem pedida: primeiro todas as mínimas; depois todas as simples.
        if minimos:
            resultados.extend(executar_minimas(pw, minimos, cpf, senha, args.timeout, oculto, args.fluxo, activity_overrides))
        if simples:
            resultados.extend(executar_simples(pw, simples, cpf, senha, args.timeout, oculto, args.fluxo, activity_overrides))

    resumo = salvar_resumo_lote(resultados)

    print("\n===== RESUMO DO LOTE =====")
    for r in resultados:
        status = "OK" if r["sucesso"] else "ERRO"
        print(f"{r['nome_base']} ({r['tipo']}): {status}")
        print(f"  Saída: {r['saida']}")
        print(f"  JSON:  {r['resultado_json']}")
    print(f"\nResumo geral: {resumo}")

    ok = all(r["sucesso"] for r in resultados)
    if args.notify:
        try:
            titulo = "Lote de RRT concluído" if ok else "Lote de RRT com erro"
            msg = f"Total: {len(resultados)}\nMínimas: {sum(1 for r in resultados if r['tipo']=='minimo')}\nSimples: {sum(1 for r in resultados if r['tipo']=='simples')}\n\nResumo:\n{resumo}"
            rrt.notify_user(titulo, msg)
        except Exception:
            pass

    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
