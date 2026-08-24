# -*- coding: utf-8 -*-
"""Converte o formulário Word em TXT antes de validar/executar.

Este arquivo NÃO altera a automação do CAU. Ele apenas lê:
  formulario_rrt_minimo.docx  -> atualiza modelo_rrt_minimo.txt
  formulario_rrt_simples.docx -> atualiza modelo_rrt_simples.txt

A estrutura do TXT é preservada: comentários, ordem das linhas e chaves técnicas
continuam iguais ao modelo original. Só os valores depois do "=" são trocados.
"""
from __future__ import annotations
import argparse
import re
from pathlib import Path
from typing import Dict, List

from app_runtime import app_base_dir, app_resource_path

try:
    from docx import Document
except Exception as exc:
    raise SystemExit("Erro: python-docx não está instalado. Rode: .\\instalar_dependencias.bat") from exc

BASE_DIR = app_base_dir()
KEY_RE = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\s*=(.*)$")
CAMPO_RE = re.compile(r"Campo\s+interno\s*:\s*([A-Za-z_][A-Za-z0-9_]*)", re.I)
MULTILINE_KEYS = {"descricao_servico"}

REQUIRED = {
    "tipo_rrt", "forma_participacao", "contratante_cnpj", "contratante_nome_razao",
    "obra_cep", "obra_tipo_logradouro", "obra_logradouro", "obra_numero",
    "obra_bairro", "obra_cidade", "obra_uf", "tipologia", "descricao_servico",
    "numero_contrato", "data_celebracao", "data_inicio", "previsao_termino",
    "projeto", "execucao", "engenharia_seguranca_trabalho",
}
CONTRATANTE_NOVO_REQUIRED = {
    "contratante_email", "contratante_tel", "tipo_contratante", "contratante_cep",
    "contratante_tipo_logradouro", "contratante_logradouro", "contratante_numero",
    "contratante_bairro", "contratante_cidade", "contratante_uf",
}

def cell_text(cell) -> str:
    lines: List[str] = []
    for p in cell.paragraphs:
        lines.append(p.text.rstrip())
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return "\n".join(lines).strip()

def read_word_form(docx_path: Path) -> Dict[str, str]:
    if not docx_path.exists():
        raise FileNotFoundError(f"Formulário Word não encontrado: {docx_path.name}")
    doc = Document(str(docx_path))
    values: Dict[str, str] = {}
    for table in doc.tables:
        for row in table.rows:
            if len(row.cells) < 2:
                continue
            left = cell_text(row.cells[0])
            m = CAMPO_RE.search(left)
            if not m:
                continue
            key = m.group(1).strip()
            values[key] = normalize_value(key, cell_text(row.cells[-1]))
    return values

def normalize_value(key: str, value: str) -> str:
    value = (value or "").replace("\u00a0", " ").strip()
    value = re.sub(r"[ \t]+", " ", value)
    if key in {"tipo_rrt", "projeto", "execucao", "engenharia_seguranca_trabalho", "contratante_cadastrado_cau"}:
        value = value.lower().replace("não", "nao")
    return value


def _is_yes(value: str) -> bool:
    v = normalize_value("ponto_aereo", value)
    return v in {"sim", "s", "1", "true", "yes", "y", "on"}


def aplicar_regras_finais_contrato(values: Dict[str, str]) -> Dict[str, str]:
    """Regras finais de contrato para todos os tipos de RRT.

    Mantém a automação principal intacta e só normaliza dados vindos do Word:
      - valor dos honorários sempre 130,68;
      - justificativa do valor vazia, para o robô ignorar o select;
      - pergunta do formulário "Essa RRT é de ponto aéreo?" decide a
        declaração de acessibilidade:
          sim -> primeira opção / atendimento às regras;
          nao -> segunda opção / não exigibilidade.
    """
    values = dict(values)
    values["valor_honorarios"] = "130,68"
    values["justificativa_valor"] = ""

    if "ponto_aereo" in values:
        values["declaracao_acessibilidade"] = "atende" if _is_yes(values.get("ponto_aereo", "")) else "nao_exigivel"
    else:
        values["declaracao_acessibilidade"] = values.get("declaracao_acessibilidade", "atende") or "atende"

    return values


def parse_current_txt(path: Path) -> Dict[str, str]:
    data: Dict[str, str] = {}
    lines = path.read_text(encoding="utf-8-sig").splitlines()
    i = 0
    while i < len(lines):
        m = KEY_RE.match(lines[i].strip())
        if not m:
            i += 1
            continue
        key, first = m.group(1), m.group(2)
        if key in MULTILINE_KEYS:
            vals = [first]
            j = i + 1
            while j < len(lines):
                stripped = lines[j].strip()
                if KEY_RE.match(stripped) or stripped.startswith("#"):
                    break
                vals.append(lines[j])
                j += 1
            data[key] = "\n".join(vals).strip()
            i = j
        else:
            data[key] = first.strip()
            i += 1
    return data

def update_txt_preserving_structure(txt_path: Path, values: Dict[str, str]) -> None:
    old_lines = txt_path.read_text(encoding="utf-8-sig").splitlines()
    out: List[str] = []
    i = 0
    while i < len(old_lines):
        line = old_lines[i]
        m = KEY_RE.match(line.strip())
        if not m:
            out.append(line)
            i += 1
            continue
        key = m.group(1)
        if key not in values:
            out.append(line)
            i += 1
            continue
        value = values.get(key, "")
        if key in MULTILINE_KEYS:
            parts = value.splitlines() or [""]
            out.append(f"{key}={parts[0]}")
            out.extend(parts[1:])
            j = i + 1
            while j < len(old_lines):
                stripped = old_lines[j].strip()
                if KEY_RE.match(stripped) or stripped.startswith("#"):
                    break
                j += 1
            i = j
        else:
            out.append(f"{key}={value}")
            i += 1
    txt_path.write_text("\n".join(out).rstrip() + "\n", encoding="utf-8")

def validate(tipo: str, values: Dict[str, str], final_data: Dict[str, str]) -> None:
    if final_data.get("tipo_rrt", "").strip().lower() != tipo:
        raise ValueError(f"O formulário/TXT está com tipo_rrt={final_data.get('tipo_rrt')!r}, mas o comando é {tipo!r}.")
    required = set(REQUIRED)
    if not _is_yes(final_data.get("contratante_cadastrado_cau", "")):
        required.update(CONTRATANTE_NOVO_REQUIRED)
    if tipo == "minimo":
        required.add("area_total_m2")
    missing = [k for k in sorted(required) if not final_data.get(k, "").strip()]
    if missing:
        raise ValueError("Campos obrigatórios vazios no Word/TXT: " + ", ".join(missing))

def update(tipo: str) -> Path:
    docx_path = BASE_DIR / f"formulario_rrt_{tipo}.docx"
    txt_path = app_resource_path(f"modelo_rrt_{tipo}.txt")
    if not txt_path.exists():
        raise FileNotFoundError(f"TXT não encontrado: {txt_path.name}")
    values = read_word_form(docx_path)
    # O tipo do comando manda; isso evita trocar mínimo/simples por engano.
    values["tipo_rrt"] = tipo
    values = aplicar_regras_finais_contrato(values)
    update_txt_preserving_structure(txt_path, values)
    final_data = parse_current_txt(txt_path)
    validate(tipo, values, final_data)
    return txt_path

def main() -> int:
    parser = argparse.ArgumentParser(description="Atualiza o TXT a partir do formulário Word, sem mexer na automação.")
    parser.add_argument("--tipo", choices=["minimo", "simples"], required=True)
    args = parser.parse_args()
    try:
        txt = update(args.tipo)
        print(f"TXT atualizado pelo Word: {txt.name}")
        return 0
    except Exception as exc:
        print(f"Erro ao atualizar TXT pelo Word: {exc}")
        return 2

if __name__ == "__main__":
    raise SystemExit(main())
