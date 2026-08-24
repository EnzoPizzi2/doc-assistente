# -*- coding: utf-8 -*-
"""Deterministic mezzanine calculation memo for specialist review."""
from __future__ import annotations

import math
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Mapping


KGF_TO_KN = 0.00980665


class MezaninoCalculationError(RuntimeError):
    """Raised when a mezzanine memo cannot be generated safely."""


def safe_filename(value: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value or "").strip())
    cleaned = cleaned.strip("._-")
    return cleaned[:80] or "mezanino"


def _text(data: Mapping[str, object], key: str) -> str:
    return str(data.get(key) or "").strip()


def _parse_positive_number(data: Mapping[str, object], key: str, label: str) -> float:
    raw = _text(data, key)
    if not raw:
        raise MezaninoCalculationError(f"Informe {label}.")
    normalized = raw.replace("\u00a0", " ").strip()
    normalized = re.sub(r"[^0-9,.\-]+", "", normalized)
    if "," in normalized and "." in normalized:
        normalized = normalized.replace(".", "").replace(",", ".")
    else:
        normalized = normalized.replace(",", ".")
    try:
        value = float(normalized)
    except ValueError as exc:
        raise MezaninoCalculationError(f"{label} deve ser numerico.") from exc
    if value <= 0:
        raise MezaninoCalculationError(f"{label} deve ser maior que zero.")
    return value


def _required_text(data: Mapping[str, object], key: str, label: str) -> str:
    value = _text(data, key)
    if not value:
        raise MezaninoCalculationError(f"Informe {label}.")
    return value


@dataclass(frozen=True)
class MezaninoInputs:
    cliente: str
    evento: str
    local: str
    stand_identificacao: str
    uso_mezanino: str
    tipo_estrutura: str
    perfil: str
    material: str
    area_m2: float
    comprimento_m: float
    largura_m: float
    altura_m: float
    capacidade_pessoas: float
    peso_medio_pessoa_kgf: float
    carga_permanente_kgf_m2: float
    carga_acidental_kgf_m2: float
    coeficiente_majoracao: float
    vao_principal_m: float
    vao_secundario_m: float
    largura_tributaria_m: float
    modulo_e_mpa: float
    ix_cm4: float
    wx_cm3: float
    tensao_admissivel_mpa: float
    limite_flecha_divisor: float
    vigas_principais: float
    vigas_secundarias: float
    pilares_apoios: float
    observacoes: str


@dataclass(frozen=True)
class MezaninoResult:
    inputs: MezaninoInputs
    carga_superficie_servico_kgf_m2: float
    carga_superficie_servico_kn_m2: float
    carga_superficie_majorada_kn_m2: float
    carga_total_servico_kgf: float
    carga_total_servico_kn: float
    carga_total_majorada_kn: float
    carga_pessoas_kgf: float
    carga_pessoas_kgf_m2: float
    capacidade_por_carga_acidental_pessoas: int
    carga_linear_servico_kn_m: float
    carga_linear_majorada_kn_m: float
    momento_maximo_knm: float
    cortante_maximo_kn: float
    tensao_estimada_mpa: float
    flecha_estimada_mm: float
    flecha_limite_mm: float
    status_tensao: str
    status_flecha: str
    status_capacidade: str


def build_inputs(data: Mapping[str, object]) -> MezaninoInputs:
    return MezaninoInputs(
        cliente=_required_text(data, "cliente", "cliente"),
        evento=_required_text(data, "evento", "evento"),
        local=_required_text(data, "local", "local"),
        stand_identificacao=_required_text(data, "stand_identificacao", "stand/pavilhao"),
        uso_mezanino=_required_text(data, "uso_mezanino", "uso do mezanino"),
        tipo_estrutura=_required_text(data, "tipo_estrutura", "tipo de estrutura"),
        perfil=_required_text(data, "perfil", "perfil estrutural"),
        material=_required_text(data, "material", "material"),
        area_m2=_parse_positive_number(data, "area_mezanino", "area do mezanino"),
        comprimento_m=_parse_positive_number(data, "comprimento_mezanino", "comprimento do mezanino"),
        largura_m=_parse_positive_number(data, "largura_mezanino", "largura do mezanino"),
        altura_m=_parse_positive_number(data, "altura_mezanino", "altura do mezanino"),
        capacidade_pessoas=_parse_positive_number(data, "capacidade_pessoas", "capacidade de pessoas"),
        peso_medio_pessoa_kgf=_parse_positive_number(data, "peso_medio_pessoa", "peso medio por pessoa"),
        carga_permanente_kgf_m2=_parse_positive_number(data, "carga_permanente", "carga permanente"),
        carga_acidental_kgf_m2=_parse_positive_number(data, "carga_acidental", "carga acidental"),
        coeficiente_majoracao=_parse_positive_number(data, "coeficiente_majoracao", "coeficiente informado"),
        vao_principal_m=_parse_positive_number(data, "vao_principal", "vao principal"),
        vao_secundario_m=_parse_positive_number(data, "vao_secundario", "vao secundario"),
        largura_tributaria_m=_parse_positive_number(data, "largura_tributaria", "largura tributaria"),
        modulo_e_mpa=_parse_positive_number(data, "modulo_e", "modulo E"),
        ix_cm4=_parse_positive_number(data, "ix_cm4", "Ix"),
        wx_cm3=_parse_positive_number(data, "wx_cm3", "Wx"),
        tensao_admissivel_mpa=_parse_positive_number(data, "tensao_admissivel", "tensao admissivel"),
        limite_flecha_divisor=_parse_positive_number(data, "limite_flecha_divisor", "divisor do limite de flecha"),
        vigas_principais=_parse_positive_number(data, "vigas_principais", "quantidade de vigas principais"),
        vigas_secundarias=_parse_positive_number(data, "vigas_secundarias", "quantidade de vigas secundarias"),
        pilares_apoios=_parse_positive_number(data, "pilares_apoios", "quantidade de pilares/apoios"),
        observacoes=_text(data, "observacoes_calculo") or _text(data, "observacoes"),
    )


def calculate_mezanino(data: Mapping[str, object]) -> MezaninoResult:
    values = build_inputs(data)
    carga_superficie_servico_kgf_m2 = values.carga_permanente_kgf_m2 + values.carga_acidental_kgf_m2
    carga_superficie_servico_kn_m2 = carga_superficie_servico_kgf_m2 * KGF_TO_KN
    carga_superficie_majorada_kn_m2 = carga_superficie_servico_kn_m2 * values.coeficiente_majoracao
    carga_total_servico_kgf = values.area_m2 * carga_superficie_servico_kgf_m2
    carga_total_servico_kn = carga_total_servico_kgf * KGF_TO_KN
    carga_total_majorada_kn = carga_total_servico_kn * values.coeficiente_majoracao

    carga_pessoas_kgf = values.capacidade_pessoas * values.peso_medio_pessoa_kgf
    carga_pessoas_kgf_m2 = carga_pessoas_kgf / values.area_m2
    capacidade_por_carga = math.floor((values.carga_acidental_kgf_m2 * values.area_m2) / values.peso_medio_pessoa_kgf)

    carga_linear_servico_kn_m = carga_superficie_servico_kn_m2 * values.largura_tributaria_m
    carga_linear_majorada_kn_m = carga_superficie_majorada_kn_m2 * values.largura_tributaria_m
    momento_maximo_knm = carga_linear_majorada_kn_m * values.vao_principal_m**2 / 8
    cortante_maximo_kn = carga_linear_majorada_kn_m * values.vao_principal_m / 2

    wx_mm3 = values.wx_cm3 * 1000
    ix_mm4 = values.ix_cm4 * 10000
    momento_nmm = momento_maximo_knm * 1_000_000
    tensao_estimada_mpa = momento_nmm / wx_mm3

    q_service_n_mm = carga_linear_servico_kn_m
    vao_mm = values.vao_principal_m * 1000
    flecha_estimada_mm = (5 * q_service_n_mm * vao_mm**4) / (384 * values.modulo_e_mpa * ix_mm4)
    flecha_limite_mm = vao_mm / values.limite_flecha_divisor

    status_tensao = "Dentro do limite informado" if tensao_estimada_mpa <= values.tensao_admissivel_mpa else "Revisar: acima do limite informado"
    status_flecha = "Dentro do limite informado" if flecha_estimada_mm <= flecha_limite_mm else "Revisar: acima do limite informado"
    status_capacidade = (
        "Dentro da carga acidental informada"
        if values.capacidade_pessoas <= capacidade_por_carga
        else "Revisar: capacidade declarada acima da carga acidental informada"
    )

    return MezaninoResult(
        inputs=values,
        carga_superficie_servico_kgf_m2=carga_superficie_servico_kgf_m2,
        carga_superficie_servico_kn_m2=carga_superficie_servico_kn_m2,
        carga_superficie_majorada_kn_m2=carga_superficie_majorada_kn_m2,
        carga_total_servico_kgf=carga_total_servico_kgf,
        carga_total_servico_kn=carga_total_servico_kn,
        carga_total_majorada_kn=carga_total_majorada_kn,
        carga_pessoas_kgf=carga_pessoas_kgf,
        carga_pessoas_kgf_m2=carga_pessoas_kgf_m2,
        capacidade_por_carga_acidental_pessoas=capacidade_por_carga,
        carga_linear_servico_kn_m=carga_linear_servico_kn_m,
        carga_linear_majorada_kn_m=carga_linear_majorada_kn_m,
        momento_maximo_knm=momento_maximo_knm,
        cortante_maximo_kn=cortante_maximo_kn,
        tensao_estimada_mpa=tensao_estimada_mpa,
        flecha_estimada_mm=flecha_estimada_mm,
        flecha_limite_mm=flecha_limite_mm,
        status_tensao=status_tensao,
        status_flecha=status_flecha,
        status_capacidade=status_capacidade,
    )


def _fmt(value: float, decimals: int = 2) -> str:
    return f"{value:.{decimals}f}".replace(".", ",")


def build_memorial_text(data: Mapping[str, object]) -> str:
    result = calculate_mezanino(data)
    values = result.inputs
    generated_at = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    lines = [
        "MEMORIAL DE CALCULO SIMPLIFICADO - MEZANINO TEMPORARIO",
        "RASCUNHO PARA REVISAO TECNICA DA ESPECIALISTA",
        "",
        "Aviso tecnico:",
        "Este memorial foi gerado automaticamente a partir dos dados informados pelo usuario.",
        "Os criterios, cargas, perfis, vao, propriedades geometricas e conclusoes devem ser revisados e validados pela especialista responsavel antes de qualquer uso externo, assinatura, protocolo ou anexo.",
        "O programa nao substitui projeto estrutural, verificacao normativa completa, detalhamento executivo, analise de ligacoes, estabilidade global, vento, imperfeicoes, flambagem, apoios, soldas, parafusos ou condicoes reais de montagem.",
        "",
        "1. Dados gerais",
        f"Cliente/expositor: {values.cliente}",
        f"Evento: {values.evento}",
        f"Local: {values.local}",
        f"Stand/pavilhao: {values.stand_identificacao}",
        f"Gerado em: {generated_at}",
        "",
        "2. Hipoteses informadas",
        f"Uso previsto do mezanino: {values.uso_mezanino}",
        f"Tipo de estrutura: {values.tipo_estrutura}",
        f"Material informado: {values.material}",
        f"Perfil analisado: {values.perfil}",
        f"Area do mezanino: {_fmt(values.area_m2)} m2",
        f"Comprimento x largura x altura: {_fmt(values.comprimento_m)} m x {_fmt(values.largura_m)} m x {_fmt(values.altura_m)} m",
        f"Vigas principais: {_fmt(values.vigas_principais, 0)}",
        f"Vigas secundarias: {_fmt(values.vigas_secundarias, 0)}",
        f"Pilares/apoios: {_fmt(values.pilares_apoios, 0)}",
        "",
        "3. Cargas e capacidade",
        f"Carga permanente informada: {_fmt(values.carga_permanente_kgf_m2)} kgf/m2",
        f"Carga acidental informada: {_fmt(values.carga_acidental_kgf_m2)} kgf/m2",
        f"Carga total de servico: {_fmt(result.carga_superficie_servico_kgf_m2)} kgf/m2 = {_fmt(result.carga_superficie_servico_kn_m2, 4)} kN/m2",
        f"Coeficiente informado pela especialista/usuario: {_fmt(values.coeficiente_majoracao, 3)}",
        f"Carga total de servico na area: {_fmt(result.carga_total_servico_kgf)} kgf = {_fmt(result.carga_total_servico_kn, 3)} kN",
        f"Carga total majorada: {_fmt(result.carga_total_majorada_kn, 3)} kN",
        f"Capacidade declarada: {_fmt(values.capacidade_pessoas, 0)} pessoa(s)",
        f"Peso medio por pessoa informado: {_fmt(values.peso_medio_pessoa_kgf)} kgf",
        f"Carga de pessoas declarada: {_fmt(result.carga_pessoas_kgf)} kgf = {_fmt(result.carga_pessoas_kgf_m2)} kgf/m2",
        f"Capacidade estimada pela carga acidental informada: {result.capacidade_por_carga_acidental_pessoas} pessoa(s)",
        f"Status da capacidade: {result.status_capacidade}",
        "",
        "4. Perfis, vaos e propriedades informadas",
        f"Vao principal adotado: {_fmt(values.vao_principal_m)} m",
        f"Vao secundario informado: {_fmt(values.vao_secundario_m)} m",
        f"Largura tributaria: {_fmt(values.largura_tributaria_m)} m",
        f"Modulo de elasticidade E: {_fmt(values.modulo_e_mpa)} MPa",
        f"Ix informado: {_fmt(values.ix_cm4)} cm4",
        f"Wx informado: {_fmt(values.wx_cm3)} cm3",
        f"Tensao admissivel informada: {_fmt(values.tensao_admissivel_mpa)} MPa",
        f"Limite de flecha informado: L/{_fmt(values.limite_flecha_divisor, 0)}",
        "",
        "5. Memoria de calculo simplificada",
        "Conversao utilizada: 1 kgf = 0,00980665 kN.",
        "Carga total de servico = area x (carga permanente + carga acidental).",
        "Carga total majorada = carga de servico x coeficiente informado.",
        "Carga linear por viga = carga distribuida x largura tributaria.",
        "Modelo de viga simplificado: viga biapoiada com carga uniformemente distribuida.",
        "Momento maximo: M = q x L2 / 8.",
        "Cortante maximo: V = q x L / 2.",
        "Tensao estimada: sigma = M / Wx.",
        "Flecha estimada: delta = 5 x q x L4 / (384 x E x Ix).",
        "",
        f"Carga linear de servico: {_fmt(result.carga_linear_servico_kn_m, 4)} kN/m",
        f"Carga linear majorada: {_fmt(result.carga_linear_majorada_kn_m, 4)} kN/m",
        f"Momento maximo estimado: {_fmt(result.momento_maximo_knm, 3)} kN.m",
        f"Cortante maximo estimado: {_fmt(result.cortante_maximo_kn, 3)} kN",
        f"Tensao estimada: {_fmt(result.tensao_estimada_mpa, 3)} MPa",
        f"Flecha estimada em servico: {_fmt(result.flecha_estimada_mm, 3)} mm",
        f"Flecha limite informada: {_fmt(result.flecha_limite_mm, 3)} mm",
        "",
        "6. Quadro de resultados para revisao",
        f"Tensao: {result.status_tensao}",
        f"Flecha: {result.status_flecha}",
        f"Capacidade: {result.status_capacidade}",
        "",
        "7. Pontos obrigatorios para revisao da especialista",
        "- Confirmar cargas permanentes e acidentais adotadas para o uso real do mezanino.",
        "- Confirmar perfil, material, propriedades Ix/Wx, ligacoes, apoios, travamentos e estabilidade global.",
        "- Confirmar verificacoes de flambagem, deslocamentos, soldas, parafusos, base de apoio e montagem temporaria.",
        "- Confirmar guarda-corpo, escada, piso, circulacao, acesso e condicoes do manual do evento/local.",
        "- Confirmar se este metodo simplificado e suficiente para o caso ou se exige calculo estrutural completo.",
        "",
        "8. Observacoes",
        values.observacoes or "Nenhuma observacao adicional informada.",
        "",
        "Conclusao preliminar:",
        "Os resultados acima constituem rascunho tecnico para revisao. A liberacao final depende de conferencia, ajustes e validacao da especialista responsavel.",
    ]
    return "\n".join(lines).strip() + "\n"


def write_memorial_txt(output_dir: str | Path, data: Mapping[str, object]) -> Path:
    folder = Path(output_dir).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = safe_filename(str(data.get("cliente") or data.get("evento") or "mezanino"))
    path = folder / f"memorial_mezanino_{base}_{timestamp}.txt"
    path.write_text(build_memorial_text(data), encoding="utf-8")
    return path
