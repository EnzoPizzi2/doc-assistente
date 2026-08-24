# -*- coding: utf-8 -*-
"""Runtime helpers shared by the CLI, GUI and packaged executable."""
from __future__ import annotations

import sys
from pathlib import Path
from typing import List


def app_base_dir() -> Path:
    """Return the public application folder or the source folder."""
    if getattr(sys, "frozen", False):
        executable_dir = Path(sys.executable).resolve().parent
        if executable_dir.name.lower() == "sistema":
            return executable_dir.parent
        return executable_dir
    return Path(__file__).resolve().parent


def app_system_dir() -> Path:
    """Return the folder containing internal resources."""
    base_dir = app_base_dir()
    if getattr(sys, "frozen", False):
        return base_dir / "Sistema"
    return base_dir


def app_input_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Entrada de Formularios"
    return app_base_dir() / "entrada de formularios"


def app_models_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Modelos de Formulario"
    return app_base_dir()


def app_created_forms_history_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Historico de Formularios Criados"
    return app_base_dir() / "historico de formularios criados"


def app_output_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Saida - Boletos e PDFs"
    return app_base_dir() / "saida"


def app_descriptions_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Descritivos Gerados"
    return app_base_dir() / "descritivos gerados"


def app_logs_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Logs"
    return app_base_dir() / "logs"


def app_nr_spreadsheets_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "NR - Planilhas"
    return app_base_dir() / "nr planilhas"


def app_nr_templates_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "NR - Templates"
    return app_base_dir() / "examples" / "nr_templates"


def app_nr_signature_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "NR - Assinatura"
    return app_base_dir() / "nr assinatura"


def app_nr_output_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "NR - Saida Certificados"
    return app_base_dir() / "nr saida certificados"


def app_antichamas_templates_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Anti-chamas - Modelos"
    return app_base_dir() / "antichamas_modelos"


def app_antichamas_output_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_base_dir() / "Anti-chamas - Saida"
    return app_base_dir() / "antichamas_saida"


def app_converted_dir() -> Path:
    if getattr(sys, "frozen", False):
        return app_system_dir() / "formularios_convertidos"
    return app_base_dir() / "formularios_convertidos"


def app_resource_path(filename: str) -> Path:
    return app_system_dir() / filename


def app_worker_path() -> Path:
    return app_system_dir() / "rrt_worker.exe"


def app_browser_dir() -> Path:
    return app_system_dir() / "ms-playwright"


def _has_packaged_chromium(browser_dir: Path) -> bool:
    return any(browser_dir.glob("chromium-*/chrome-win64/chrome.exe"))


def portable_integrity_issues(
    system_dir: Path | None = None,
    *,
    require_worker: bool = True,
    require_browser: bool = False,
) -> List[str]:
    """List missing files in a portable package using user-facing messages."""
    internal = system_dir or app_system_dir()
    required = [
        (internal / "activity_catalog.json", "catalogo inicial de atividades"),
        (internal / "modelo_rrt_minimo.txt", "modelo TXT de RRT minimo"),
        (internal / "modelo_rrt_simples.txt", "modelo TXT de RRT simples"),
        (internal / "prompt_memorial_mezanino_empresa.md", "prompt interno do memorial de mezanino"),
        (internal / "prompt_memorial_calculo_empresa.md", "prompt interno do memorial de calculo"),
        (internal / "DOC-TIMBRADO-W.docx", "papel timbrado dos memoriais"),
        (internal.parent / "Modelos de Formulario" / "formulario_rrt_minimo_exemplo_limpo.docx", "modelo Word de RRT minimo"),
        (internal.parent / "Modelos de Formulario" / "formulario_rrt_simples_exemplo_limpo.docx", "modelo Word de RRT simples"),
        (internal.parent / "Modelos de Formulario" / "formulario_rrt_antichamas_minimo_exemplo.docx", "modelo Word de RRT/Anti-chamas minimo"),
        (internal.parent / "Modelos de Formulario" / "formulario_rrt_antichamas_simples_exemplo.docx", "modelo Word de RRT/Anti-chamas simples"),
        (internal.parent / "Anti-chamas - Modelos" / "atestado_ignifugacao_modelo.docx", "modelo de atestado de ignifugacao"),
        (internal.parent / "Anti-chamas - Modelos" / "anexo_q_cmar_modelo.docx", "modelo de Anexo Q CMAR"),
        (internal.parent / "Anti-chamas - Modelos" / "atestado_materiais_acabamento_modelo.docx", "modelo de atestado de materiais e acabamento"),
        (internal.parent / "Anti-chamas - Modelos" / "certificado_antichamas_modelo.pdf", "modelo de certificado antichamas"),
    ]
    if require_worker:
        required.insert(0, (internal / "rrt_worker.exe", "worker de automacao"))

    issues = [
        f"Pacote incompleto: {label} nao encontrado em '{path}'."
        for path, label in required
        if not path.is_file()
    ]
    if require_browser:
        browser_dir = internal / "ms-playwright"
        if not browser_dir.is_dir() or not _has_packaged_chromium(browser_dir):
            issues.append(
                "Pacote incompleto: navegador Playwright nao encontrado em "
                f"'{browser_dir}'."
            )
    references_dir = internal / "memorial_calculo_referencias"
    required_references = [
        "padrao_doc_estruturas_1_a_4.xlsm",
        "padrao_2025_estrutura_aerea.xlsx",
        "modelo_gl_1_a_4_estruturas.xlsm",
        "exemplo_gl_1_a_4_lacerda.xlsm",
        "exemplo_gl_1_a_4_lacerda_projeto.pdf",
        "modelo_2025_estrutura_aerea.xlsx",
        "exemplo_2025_socesp_astrazeneca.xlsx",
        "exemplo_2025_socesp_astrazeneca_projeto.pdf",
    ]
    if not references_dir.is_dir():
        issues.append(f"Pacote incompleto: referencias internas de memorial de calculo nao encontradas em '{references_dir}'.")
    else:
        for filename in required_references:
            path = references_dir / filename
            if not path.is_file():
                issues.append(f"Pacote incompleto: referencia interna de memorial de calculo nao encontrada em '{path}'.")
    return issues


def runtime_integrity_issues(
    *,
    require_worker: bool = True,
    require_browser: bool = False,
) -> List[str]:
    """Validate portable builds while leaving source-mode dependencies flexible."""
    if not getattr(sys, "frozen", False):
        return []
    return portable_integrity_issues(
        require_worker=require_worker,
        require_browser=require_browser,
    )
