# -*- coding: utf-8 -*-
"""Converte todos os formulários Word da pasta 'entrada de formularios'.

Não executa o CAU. Apenas:
  1. lê todos os .docx da pasta de entrada;
  2. identifica se cada formulário é mínimo ou simples;
  3. gera um TXT por formulário, com contagem separada por categoria;
  4. salva em formularios_convertidos/minimos_convertidos ou simples_convertidos.

Os modelos base usados são:
  modelo_rrt_minimo.txt
  modelo_rrt_simples.txt
"""
from __future__ import annotations

import argparse
import json
import shutil
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List

from app_runtime import (
    app_base_dir,
    app_converted_dir,
    app_input_dir,
    app_resource_path,
)
from batch_state import BatchItem, item_by_internal_filename
from atualizar_txt_por_word import (
    read_word_form,
    update_txt_preserving_structure,
    parse_current_txt,
    validate,
    aplicar_regras_finais_contrato,
)

BASE_DIR = app_base_dir()
ENTRADA_DIR = app_input_dir()
CONVERTIDOS_DIR = app_converted_dir()
MIN_DIR = CONVERTIDOS_DIR / "minimos_convertidos"
SIMP_DIR = CONVERTIDOS_DIR / "simples_convertidos"
MANIFEST_PATH = CONVERTIDOS_DIR / "manifesto_lote.json"


def _sem_acentos(texto: str) -> str:
    texto = str(texto or "")
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    return texto.lower().strip()


def _docx_text(path: Path) -> str:
    try:
        from docx import Document
    except Exception as exc:
        raise SystemExit("Erro: python-docx não está instalado. Rode .\\instalar_dependencias.bat") from exc
    doc = Document(str(path))
    partes: List[str] = []
    for p in doc.paragraphs:
        if p.text:
            partes.append(p.text)
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.text:
                        partes.append(p.text)
    return "\n".join(partes)


def identificar_tipo(docx_path: Path, valores: Dict[str, str]) -> str:
    bruto = _sem_acentos(valores.get("tipo_rrt", ""))
    if "minimo" in bruto or "minima" in bruto:
        return "minimo"
    if "simples" in bruto:
        return "simples"

    texto = _sem_acentos(_docx_text(docx_path))
    if "rrt minimo" in texto or "tipo_rrt minimo" in texto or "tipo_rrt=minimo" in texto:
        return "minimo"
    if "rrt simples" in texto or "tipo_rrt simples" in texto or "tipo_rrt=simples" in texto:
        return "simples"

    raise ValueError(
        f"Não foi possível identificar se o formulário é mínimo ou simples: {docx_path.name}. "
        "Preencha o campo interno tipo_rrt no Word."
    )


def limpar_convertidos() -> None:
    for d in [MIN_DIR, SIMP_DIR]:
        d.mkdir(parents=True, exist_ok=True)
        for p in d.glob("*.txt"):
            p.unlink()
    CONVERTIDOS_DIR.mkdir(exist_ok=True)
    if MANIFEST_PATH.exists():
        MANIFEST_PATH.unlink()


@dataclass
class Convertido:
    tipo: str
    ordem: int
    origem: str
    txt: str
    nome_base: str
    atividades_no_word: bool
    formulario_id: str = ""
    original_path: str = ""
    original_stem: str = ""
    internal_filename: str = ""
    source_kind: str = ""


def contem_campos_atividade(valores: Dict[str, str]) -> bool:
    for key in valores:
        if key in {"projeto", "execucao"}:
            return True
        if key.startswith("projeto_") or key.startswith("execucao_"):
            return True
    return False


def limpar_atividades_do_modelo(valores: Dict[str, str], template_data: Dict[str, str]) -> Dict[str, str]:
    """Quando o Word novo nao tem atividades, zera as atividades herdadas do TXT modelo."""
    limpos = dict(valores)
    limpos["projeto"] = "nao"
    limpos["execucao"] = "nao"
    for key in template_data:
        if key.startswith("projeto_") or key.startswith("execucao_"):
            if key.endswith("_quantidade") or key.endswith("_unidade"):
                limpos[key] = ""
            else:
                limpos[key] = "nao"
    return limpos


def _path_for_manifest(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(BASE_DIR))
    except ValueError:
        return str(path.resolve())


def converter_um(
    docx_path: Path,
    tipo: str,
    ordem: int,
    valores: Dict[str, str],
    batch_item: BatchItem | None = None,
) -> Convertido:
    if tipo == "minimo":
        template = app_resource_path("modelo_rrt_minimo.txt")
        out_dir = MIN_DIR
        nome_base = f"rrt_minima_{ordem}"
    else:
        template = app_resource_path("modelo_rrt_simples.txt")
        out_dir = SIMP_DIR
        nome_base = f"rrt_simples_{ordem}"

    out_dir.mkdir(parents=True, exist_ok=True)
    out_txt = out_dir / f"{nome_base}.txt"
    shutil.copyfile(template, out_txt)

    # O tipo identificado manda no TXT final. Isso evita formulário de um tipo cair no modelo errado.
    atividades_no_word = contem_campos_atividade(valores)
    valores = dict(valores)
    valores["tipo_rrt"] = tipo
    if not atividades_no_word:
        valores = limpar_atividades_do_modelo(valores, parse_current_txt(out_txt))
    valores = aplicar_regras_finais_contrato(valores)
    update_txt_preserving_structure(out_txt, valores)
    final_data = parse_current_txt(out_txt)
    validate(tipo, valores, final_data)

    return Convertido(
        tipo=tipo,
        ordem=ordem,
        origem=_path_for_manifest(docx_path),
        txt=str(out_txt.relative_to(BASE_DIR)),
        nome_base=nome_base,
        atividades_no_word=atividades_no_word,
        formulario_id=batch_item.id if batch_item else "",
        original_path=batch_item.original_path if batch_item else str(docx_path.resolve()),
        original_stem=batch_item.original_stem if batch_item else docx_path.stem,
        internal_filename=batch_item.internal_filename if batch_item else docx_path.name,
        source_kind=batch_item.source_kind if batch_item else "legacy_internal",
    )


def converter_todos(limpar: bool = True) -> Dict[str, List[Convertido]]:
    ENTRADA_DIR.mkdir(exist_ok=True)
    MIN_DIR.mkdir(parents=True, exist_ok=True)
    SIMP_DIR.mkdir(parents=True, exist_ok=True)
    if limpar:
        limpar_convertidos()

    arquivos = sorted(
        p for p in ENTRADA_DIR.glob("*.docx")
        if p.is_file() and not p.name.startswith("~$")
    )
    if not arquivos:
        raise FileNotFoundError(
            f"Nenhum formulário .docx encontrado na pasta '{ENTRADA_DIR.name}'."
        )

    minimos: List[Convertido] = []
    simples: List[Convertido] = []
    erros: List[str] = []
    batch_items = item_by_internal_filename(ENTRADA_DIR)

    for docx_path in arquivos:
        try:
            valores = read_word_form(docx_path)
            tipo = identificar_tipo(docx_path, valores)
            batch_item = batch_items.get(docx_path.name.lower())
            if tipo == "minimo":
                conv = converter_um(docx_path, tipo, len(minimos) + 1, valores, batch_item)
                minimos.append(conv)
            else:
                conv = converter_um(docx_path, tipo, len(simples) + 1, valores, batch_item)
                simples.append(conv)
        except Exception as exc:
            erros.append(f"{docx_path.name}: {exc}")

    manifesto = {
        "entrada": str(ENTRADA_DIR.relative_to(BASE_DIR)),
        "total_formularios": len(arquivos),
        "total_minimos": len(minimos),
        "total_simples": len(simples),
        "minimos": [c.__dict__ for c in minimos],
        "simples": [c.__dict__ for c in simples],
        "erros": erros,
    }
    MANIFEST_PATH.write_text(json.dumps(manifesto, ensure_ascii=False, indent=2), encoding="utf-8")

    if erros:
        raise RuntimeError("Erros na conversão:\n" + "\n".join(erros))

    return {"minimo": minimos, "simples": simples}


def imprimir_resumo(convertidos: Dict[str, List[Convertido]]) -> None:
    minimos = convertidos.get("minimo", [])
    simples = convertidos.get("simples", [])
    total = len(minimos) + len(simples)
    print("\n===== FORMULÁRIOS IDENTIFICADOS =====")
    print(f"Total na entrada: {total}")
    print(f"RRT mínimo:       {len(minimos)}")
    print(f"RRT simples:      {len(simples)}")
    if minimos:
        print("\nMínimos convertidos:")
        for c in minimos:
            print(f"  {c.nome_base}: {c.origem} -> {c.txt}")
    if simples:
        print("\nSimples convertidos:")
        for c in simples:
            print(f"  {c.nome_base}: {c.origem} -> {c.txt}")
    print(f"\nManifesto: {MANIFEST_PATH}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Converte formulários Word em TXT por lote.")
    parser.add_argument("--nao-limpar", action="store_true", help="Não apaga TXT antigos da pasta formularios_convertidos antes de converter.")
    args = parser.parse_args()
    try:
        convertidos = converter_todos(limpar=not args.nao_limpar)
        imprimir_resumo(convertidos)
        return 0
    except Exception as exc:
        print(f"\nERRO: {exc}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
