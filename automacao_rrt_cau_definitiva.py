"""
automacao_rrt_cau_definitiva.py
========================
Versão definitiva auditada. Correções consolidadas a partir de todas as versões, logs e saídas:
  1. _sync_active_page(): detecta quando o SSO fecha a aba original e redireciona
     self.page para a aba ativa, evitando TargetClosedError.
  2. Session watchdog: se a tela de login aparecer no meio do fluxo (sessão
     expirada em 60 min), o bot faz re-login automaticamente e retoma.
  3. Sem loops infinitos: toda espera tem deadline explícito; wait_small/
     wait_until_not_busy nunca propagam exceções de página fechada.
  4. _vincular_atividades reescrito: usa get_by_role + force=True para garantir
     que "Vincular Atividade" seja sempre clicado independente de overlays.
  5. Delays reduzidos em ~50%: SMALL_WAIT_MS 900→400, STEP_WAIT_MS 1500→700.
  6. --timeout CLI: tempo máximo por fluxo em minutos (default 15).
  7. Correção pós-log 2026-05-11 21:22: se /rrt/2/incluir ficar apenas
     no shell Angular com modal-loader, o bot espera mais, recarrega a rota
     e só continua quando uma etapa real do cadastro for renderizada.
  8. Correção pós-log 2026-05-11 21:40: na etapa Contratante, usa os ids reais
     inputTipoDocumento/inputTipoContratante/inputCep0 e CEP 00000-000 para não
     deixar campos obrigatórios vazios.
  9. Correção pós-log 2026-05-11 22:03: na aba Dados do Contrato, preenche datas
     por componentes de calendário e NÃO mexe em valor/justificativa.
  10. Correção pós-log 2026-05-12 11:02: previsão de término agora é
      preenchida por digitação, fallback Angular e fallback no datepicker; só depois
      tenta marcar a declaração de tempestividade RRT NORMAL.
"""
from __future__ import annotations
import argparse
import copy
import json
import logging
import os
import re
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from getpass import getpass
from pathlib import Path
from typing import Any, Dict, List, Mapping, Optional, Sequence
from urllib.parse import urljoin
from playwright.sync_api import (
    BrowserContext,
    Download,
    Locator,
    Page,
    Playwright,
    sync_playwright,
)
from app_runtime import app_base_dir, app_logs_dir, app_output_dir
from activity_catalog import (
    activity_occurrences,
    catalog_from_option_texts,
    code_to_key,
    codes_for_prefix,
    load_activity_catalog,
    save_activity_catalog,
)
from retification import (
    activity_diff,
    retification_record_hash,
    snapshot_hash,
    validate_activity_change,
    validate_proposal,
)
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="backslashreplace")
    sys.stderr.reconfigure(encoding="utf-8", errors="backslashreplace")
except Exception:
    pass
# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------
APP_NAME = "automacao_rrt_cau_definitiva"
BASE_DIR = app_base_dir()
OUT_DIR = app_output_dir()
LOG_DIR = app_logs_dir()
OUT_DIR.mkdir(exist_ok=True)
LOG_DIR.mkdir(exist_ok=True)
ACTION_TIMEOUT_MS = 8000   # reduzido de 10 000
OPTIONAL_ACTION_TIMEOUT_MS = 1200  # campos opcionais ausentes nao devem atrasar cada etapa
NAV_TIMEOUT_MS = 18000     # reduzido de 20 000
SMALL_WAIT_MS = 400        # reduzido de 900
STEP_WAIT_MS = 700         # reduzido de 1 500
CADASTRO_LOAD_TIMEOUT_MS = 90000  # espera máxima para a SPA renderizar a tela de cadastro
CADASTRO_RELOAD_TIMEOUT_MS = 60000  # espera após recarregar rota presa no loader
DEFAULT_FLOW_TIMEOUT_MIN = 15  # aborta o fluxo se demorar mais que isso
DEFAULT_EMPRESA_CONTRATADA = os.environ.get(
    "DOC_ASSISTENTE_EMPRESA_CONTRATADA",
    "EMPRESA DEMONSTRACAO LTDA",
).strip()
DEFAULT_EMPRESA_CONTRATADA_TERMS = [
    term.strip().lower()
    for term in DEFAULT_EMPRESA_CONTRATADA.split("|")
    if term.strip()
]
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_DIR / f"{APP_NAME}.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
logger = logging.getLogger(APP_NAME)
URL_PORTAL = "https://rrt-profissional.caubr.gov.br/"
DEFAULT_PROJECT_ACTIVITY_CODES = ["1.1.4", "1.2.5", "1.5.5", "1.5.7"]
DEFAULT_EXEC_ACTIVITY_CODES = ["2.1.3", "2.2.5", "2.5.5", "2.5.7"]
BROWSER_ARGS = [
    "--disable-blink-features=AutomationControlled",
    "--no-sandbox",
    "--disable-dev-shm-usage",
]
# ---------------------------------------------------------------------------
# Dataclasses
# ---------------------------------------------------------------------------
@dataclass
class ActivityChoice:
    code: str
    quantity: str
    unit: str
@dataclass
class RRTForm:
    tipo_rrt: str
    forma_participacao: str
    contratante_cadastrado_cau: str
    contratante_cnpj: str
    contratante_nome_razao: str
    contratante_email: str
    contratante_tel: str
    tipo_contratante: str
    contratante_cep: str
    contratante_tipo_logradouro: str
    contratante_logradouro: str
    contratante_numero: str
    contratante_complemento: str
    contratante_bairro: str
    contratante_cidade: str = ""
    contratante_uf: str = "SP"
    contratante_pais: str = "Brasil"
    obra_cep: str = ""
    obra_tipo_logradouro: str = ""
    obra_logradouro: str = ""
    obra_numero: str = ""
    obra_complemento: str = ""
    obra_bairro: str = ""
    obra_cidade: str = ""
    obra_uf: str = "SP"
    obra_pais: str = "Brasil"
    obra_telefone: str = ""
    tipologia: str = "Não se aplica"
    descricao_servico: str = ""
    declaracao_acessibilidade: str = "atende"
    numero_contrato: str = ""
    data_celebracao: str = ""
    data_inicio: str = ""
    previsao_termino: str = ""
    valor_honorarios: str = ""
    justificativa_valor: str = "Não informado"
    arquivo_comprovante_extemporaneo: str = ""
    area_total_m2: str = ""
    projeto: bool = False
    execucao: bool = False
    engenharia_seguranca_trabalho: bool = False
    projeto_atividades: List[ActivityChoice] = field(default_factory=list)
    execucao_atividades: List[ActivityChoice] = field(default_factory=list)
@dataclass
class BoletoResult:
    pdf_path: str = ""
    linha_digitavel: str = ""
    codigo_barras: str = ""
    numero_rrt: str = ""
    debug_path: str = ""
@dataclass
class EmissaoItem:
    tipo_fluxo: str
    sucesso: bool
    mensagem: str
    boleto_pdf: str = ""
    pdf_central: str = ""
    pdf_pasta_cliente: str = ""
    erro_copia_cliente: str = ""
    numero_rrt: str = ""
    submission_started: bool = False
    linha_digitavel: str = ""
    codigo_barras: str = ""
    debug_path: str = ""
    rrt_txt_central: str = ""
    rrt_txt_cliente: str = ""
    erro_copia_txt_cliente: str = ""
# ---------------------------------------------------------------------------
# Utilitários de texto
# ---------------------------------------------------------------------------
def normalize_spaces(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()
def strip_accents(text: str) -> str:
    return "".join(
        ch for ch in unicodedata.normalize("NFKD", str(text or ""))
        if not unicodedata.combining(ch)
    )
def normalize_cmp(text: str) -> str:
    return normalize_spaces(strip_accents(text)).lower()
def digits_only(text: str) -> str:
    return re.sub(r"\D+", "", str(text or ""))
def str_to_bool(value: str) -> bool:
    return normalize_spaces(value).lower() in {"1", "true", "sim", "s", "yes", "y", "on"}
def sanitize_filename(name: str) -> str:
    safe = re.sub(r"[^\w.\-]+", "_", name, flags=re.UNICODE).strip("._")
    return safe or "arquivo"
def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    stem, suffix = path.stem, path.suffix
    for i in range(1, 1000):
        candidate = path.with_name(f"{stem}_{i}{suffix}")
        if not candidate.exists():
            return candidate
    return path.with_name(f"{stem}_{time.strftime('%H%M%S')}{suffix}")
def extract_rrt_number(text: str) -> str:
    """Extract a visible RRT identifier without mistaking CPF or boleto digits."""
    normalized = normalize_spaces(text)
    patterns = [
        r"\bRRT\s+(?:SIMPLES|M[IÍ]NIMO|SOCIAL|M[UÚ]LTIPLO(?:\s+MENSAL)?|DERIVADO)\s*:\s*([A-Z0-9][A-Z0-9./-]{5,})\b",
        r"\bRRT\s*(?:N\s*[º°O.?]?\s*)?[:\-]?\s*([A-Z0-9][A-Z0-9./-]{5,})\b",
        r"\bRegistro\s+de\s+Responsabilidade\s+T[eé?]cnica\s*(?:N\s*[º°O.?]?\s*)?[:\-]?\s*([A-Z0-9][A-Z0-9./-]{5,})\b",
    ]
    for pattern in patterns:
        match = re.search(pattern, normalized, re.I)
        if not match:
            continue
        value = match.group(1).strip(" .:-")
        digits = re.sub(r"\D+", "", value)
        if 6 <= len(digits) <= 20:
            return value
    return ""
def parse_rrt_registration_status(text: str) -> Dict[str, object]:
    """Read the prominent RRT registration line from the detail page."""
    body = normalize_spaces(text)
    normalized = normalize_cmp(body)
    title_match = re.search(
        r"\brrt\s+(minimo|simples|multiplo(?:\s+mensal)?|social)\s*:\s*"
        r"(nao\s+registrado|[a-z0-9./-]+)"
        r"(?:\s*-\s*(.+?))?(?=\s+responsavel|\s+detalhes\s+do\s+rrt|$)",
        normalized,
        re.I,
    )
    title = normalize_spaces(title_match.group(0)) if title_match else ""
    modalidade = f"RRT {normalize_spaces(title_match.group(1)).upper()}" if title_match else ""
    visible_number = normalize_spaces(title_match.group(2)) if title_match else ""
    status_text = normalize_spaces(title_match.group(3)) if title_match and title_match.group(3) else ""
    title_cmp = normalize_cmp(title or body)
    pending = "nao registrado" in title_cmp
    approved = "registrado e apto a baixa" in title_cmp and not pending
    if pending:
        state = "nao_aprovada"
    elif approved:
        state = "aprovada"
    else:
        state = "indeterminada"
    return {
        "approval_state": state,
        "approved": approved,
        "pending": pending,
        "registration_title": title,
        "registered_rrt_number": "" if pending else visible_number,
        "registration_status": status_text,
        "modalidade_titulo": modalidade,
        "status_text_found": bool(title_match),
        "status_page_normalized": normalized[:1000],
    }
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
def normalize_money(value: str) -> str:
    value = normalize_spaces(value)
    if not value or "," in value:
        return value
    if "." in value:
        whole, frac = value.rsplit(".", 1)
        if len(frac) == 2:
            return f"{whole},{frac}"
    return value
def format_cep_for_cau(value: str) -> str:
    """Normaliza CEP para a máscara usada pelo CAU: 00000-000."""
    digits = re.sub(r"\D", "", str(value or ""))
    if len(digits) == 8:
        return f"{digits[:5]}-{digits[5:]}"
    return normalize_spaces(value)
def tipo_documento_por_numero(value: str) -> str:
    """Escolhe o tipo de documento pelo tamanho do CPF/CNPJ informado."""
    digits = re.sub(r"\D", "", str(value or ""))
    if len(digits) == 14:
        return "Cadastro Nacional de Pessoa Jurídica - CNPJ"
    if len(digits) == 11:
        return "Cadastro de Pessoa Física - CPF"
    return "Registro Nacional Migratório – RNM"
def validate_date_ddmmyyyy(value: str, field_name: str) -> None:
    if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", value or ""):
        raise ValueError(f"{field_name} deve estar em DD/MM/AAAA. Recebido: {value}")
    try:
        datetime.strptime(value, "%d/%m/%Y")
    except ValueError as e:
        raise ValueError(f"{field_name} tem data inválida: {value}") from e
def option_variants(value: str) -> List[str]:
    v = normalize_spaces(value)
    variants: List[str] = [v, v.title(), v.capitalize(), v.lower(), v.upper()]
    mapping: Dict[str, List[str]] = {
        "simples":   ["RRT Simples", "Simples"],
        "minimo":    ["RRT Mínimo", "RRT Minimo", "Mínimo", "Minimo"],
        "individual": ["Individual", "INDIVIDUAL"],
        "nao se aplica":   ["Não se aplica", "Nao se aplica", "NÃO SE APLICA"],
        "nao informado":   ["Não informado", "Não Informado", "NÃO INFORMADO"],
        "corporativo ou administrativo": ["Corporativo ou Administrativo", "CORPORATIVO OU ADMINISTRATIVO"],
        "projeto":   ["Projeto", "PROJETO", "Grupo 1 - Projeto", "Grupo 1"],
        "execucao":  ["Execução", "EXECUÇÃO", "Execucao", "EXECUCAO", "Grupo 2 - Execução", "Grupo 2"],
        "execução":  ["Execução", "EXECUÇÃO", "Execucao", "EXECUCAO", "Grupo 2 - Execução", "Grupo 2"],
        "rodovia":   ["Rodovia", "RODOVIA"],
        "un":        ["UN", "Un", "Unidade"],
        "kva":       ["kVA", "KVA", "kva"],
        "m²":        ["m²", "M²", "m2", "M2"],
    }
    variants.extend(mapping.get(normalize_cmp(v), []))
    seen: List[str] = []
    for x in variants:
        if x and x not in seen:
            seen.append(x)
    return seen
# ---------------------------------------------------------------------------
# Parse TXT
# ---------------------------------------------------------------------------
MULTILINE_KEYS = {"descricao_servico"}
_VALID_KEY = re.compile(r"^([A-Za-z_][A-Za-z0-9_]*)\s*=(.*)$")
def parse_txt(path: Path) -> Dict[str, str]:
    if not path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {path}")
    data: Dict[str, str] = {}
    current_key: Optional[str] = None
    current_lines: List[str] = []
    def flush() -> None:
        nonlocal current_key, current_lines
        if current_key is not None:
            data[current_key] = "\n".join(current_lines).strip()
        current_key = None
        current_lines = []
    with path.open("r", encoding="utf-8-sig") as f:
        for lineno, raw in enumerate(f, 1):
            line = raw.rstrip("\r\n")
            stripped = line.strip()
            if not stripped:
                if current_key in MULTILINE_KEYS and current_lines:
                    current_lines.append("")
                continue
            if stripped.startswith("#"):
                continue
            m = _VALID_KEY.match(stripped)
            if m:
                flush()
                current_key = m.group(1).strip()
                current_lines = [m.group(2).strip()]
                continue
            if current_key in MULTILINE_KEYS:
                current_lines.append(stripped)
                continue
            raise ValueError(
                f"Linha {lineno} inválida (sem '='): {line}. "
                "Use chave=valor ou coloque no campo descricao_servico."
            )
    flush()
    return data
def build_activity_choices(raw: Dict[str, str], prefix: str, allowed: Optional[List[str]] = None) -> List[ActivityChoice]:
    result: List[ActivityChoice] = []
    if allowed is None:
        fallback = DEFAULT_PROJECT_ACTIVITY_CODES if prefix == "projeto" else DEFAULT_EXEC_ACTIVITY_CODES
        allowed = codes_for_prefix(prefix, raw=raw, base_dir=BASE_DIR) or fallback
    for code in allowed:
        for occurrence in range(1, activity_occurrences(code) + 1):
            key = code_to_key(prefix, code, occurrence)
            if str_to_bool(raw.get(key, "nao")):
                qty  = raw.get(f"{key}_quantidade", "").strip()
                unit = raw.get(f"{key}_unidade", "").strip()
                if not qty or not unit:
                    suffix = "" if occurrence == 1 else f" (ocorrencia {occurrence})"
                    raise ValueError(f"Atividade {code}{suffix} marcada como sim, mas faltou quantidade/unidade.")
                result.append(ActivityChoice(code=code, quantity=qty, unit=unit))
    return result
def build_form(raw: Dict[str, str]) -> RRTForm:
    g = lambda k, d="": raw.get(k, d).strip()
    form = RRTForm(
        tipo_rrt=g("tipo_rrt", "simples").lower(),
        forma_participacao=g("forma_participacao", "INDIVIDUAL"),
        contratante_cadastrado_cau=g("contratante_cadastrado_cau", ""),
        contratante_cnpj=g("contratante_cnpj"),
        contratante_nome_razao=g("contratante_nome_razao"),
        contratante_email=g("contratante_email"),
        contratante_tel=g("contratante_tel"),
        tipo_contratante=g("tipo_contratante", "Pessoa Jurídica de Direito Privado"),
        contratante_cep=g("contratante_cep"),
        contratante_tipo_logradouro=g("contratante_tipo_logradouro"),
        contratante_logradouro=g("contratante_logradouro"),
        contratante_numero=g("contratante_numero"),
        contratante_complemento=g("contratante_complemento"),
        contratante_bairro=g("contratante_bairro"),
        contratante_cidade=g("contratante_cidade"),
        contratante_uf=g("contratante_uf", "SP"),
        contratante_pais=g("contratante_pais", "Brasil"),
        obra_cep=g("obra_cep"),
        obra_tipo_logradouro=g("obra_tipo_logradouro"),
        obra_logradouro=g("obra_logradouro"),
        obra_numero=g("obra_numero"),
        obra_complemento=g("obra_complemento"),
        obra_bairro=g("obra_bairro"),
        obra_cidade=g("obra_cidade"),
        obra_uf=g("obra_uf", "SP"),
        obra_pais=g("obra_pais", "Brasil"),
        obra_telefone=g("obra_telefone"),
        tipologia=g("tipologia", "Não se aplica"),
        descricao_servico=g("descricao_servico"),
        declaracao_acessibilidade=g("declaracao_acessibilidade", "atende").lower(),
        numero_contrato=g("numero_contrato"),
        data_celebracao=g("data_celebracao"),
        data_inicio=g("data_inicio"),
        previsao_termino=g("previsao_termino"),
        valor_honorarios=g("valor_honorarios"),
        justificativa_valor=g("justificativa_valor", "Não informado"),
        arquivo_comprovante_extemporaneo=g("arquivo_comprovante_extemporaneo"),
        area_total_m2=g("area_total_m2"),
        projeto=str_to_bool(g("projeto", "nao")),
        execucao=str_to_bool(g("execucao", "nao")),
        engenharia_seguranca_trabalho=str_to_bool(g("engenharia_seguranca_trabalho", "nao")),
    )
    form.projeto_atividades  = build_activity_choices(raw, "projeto")
    form.execucao_atividades = build_activity_choices(raw, "execucao")
    validate_form(form)
    return form
def validate_form(form: RRTForm) -> None:
    req = {
        "tipo_rrt": form.tipo_rrt,
        "forma_participacao": form.forma_participacao,
        "contratante_cnpj": form.contratante_cnpj,
        "contratante_nome_razao": form.contratante_nome_razao,
        "obra_cep": form.obra_cep,
        "obra_tipo_logradouro": form.obra_tipo_logradouro,
        "obra_numero": form.obra_numero,
        "obra_telefone": form.obra_telefone,
        "tipologia": form.tipologia,
        "descricao_servico": form.descricao_servico,
        "numero_contrato": form.numero_contrato,
        "data_celebracao": form.data_celebracao,
        "data_inicio": form.data_inicio,
        "previsao_termino": form.previsao_termino,
    }
    if not str_to_bool(form.contratante_cadastrado_cau):
        req.update({
            "contratante_email": form.contratante_email,
            "contratante_tel": form.contratante_tel,
            "contratante_cep": form.contratante_cep,
            "contratante_tipo_logradouro": form.contratante_tipo_logradouro,
            "contratante_logradouro": form.contratante_logradouro,
            "contratante_numero": form.contratante_numero,
            "contratante_bairro": form.contratante_bairro,
            "contratante_cidade": form.contratante_cidade,
            "contratante_uf": form.contratante_uf,
        })
    missing = [k for k, v in req.items() if not normalize_spaces(v)]
    if missing:
        raise ValueError("Campos obrigatórios ausentes: " + ", ".join(missing))
    validate_date_ddmmyyyy(form.data_celebracao, "data_celebracao")
    validate_date_ddmmyyyy(form.data_inicio, "data_inicio")
    validate_date_ddmmyyyy(form.previsao_termino, "previsao_termino")
    if form.tipo_rrt not in {"simples", "minimo"}:
        raise ValueError("tipo_rrt deve ser simples ou minimo.")
    if not form.projeto and not form.execucao:
        raise ValueError("Marque pelo menos projeto=sim ou execucao=sim.")
    if form.projeto and not form.projeto_atividades:
        raise ValueError("Projeto marcado como sim, mas nenhuma atividade de projeto foi marcada.")
    if form.execucao and not form.execucao_atividades:
        raise ValueError("Execução marcada como sim, mas nenhuma atividade de execução foi marcada.")
    if form.tipo_rrt == "minimo":
        if not form.area_total_m2:
            raise ValueError("Para tipo_rrt=minimo, informe area_total_m2.")
        try:
            area = float(form.area_total_m2.replace(",", "."))
        except ValueError as e:
            raise ValueError("area_total_m2 inválida.") from e
        if area > 70:
            raise ValueError("RRT mínimo exige area_total_m2 <= 70.")
    form.valor_honorarios = normalize_money(form.valor_honorarios)
# ---------------------------------------------------------------------------
# Helpers de page (todas as funções tratam exceções e nunca lançam para o loop)
# ---------------------------------------------------------------------------
def wait_small(page: Page, ms: int = SMALL_WAIT_MS) -> None:
    """Pausa curta — nunca propaga exceção de página fechada."""
    try:
        page.wait_for_timeout(ms)
    except Exception:
        pass
def wait_until_not_busy(page: Page, timeout_ms: int = 20000) -> None:
    """Espera loaders sumirem; sai se a página fechar."""
    end = time.monotonic() + timeout_ms / 1000
    LOADERS = [
        '.modal-loader.show',
        '.modal-loader[style*="display: flex"]',
        '.modal.fade.in.show',
        'loader .modal-loader',
    ]
    while time.monotonic() < end:
        try:
            if not any(
                page.locator(sel).first.is_visible(timeout=200)
                for sel in LOADERS
            ):
                return
        except Exception:
            return
        try:
            page.wait_for_timeout(400)
        except Exception:
            return
def page_contains_login_form(page: Page) -> bool:
    def any_visible(sels: List[str]) -> bool:
        for sel in sels:
            try:
                if page.locator(sel).first.is_visible(timeout=300):
                    return True
            except Exception:
                pass
        return False
    try:
        cpf   = any_visible([
            'input#inputCpfCnpj', 'input[name="cpfCnpj"]', 'input[placeholder*="CPF" i]',
            'input#inputCpf', 'input[name*="cpf" i]', 'input[id*="cpf" i]',
        ])
        senha = any_visible(['input#inputSenha', 'input[type="password"]', 'input[name*="senha" i]'])
        btn   = any_visible(['button:has-text("Acessar")', 'button:has-text("Entrar")', 'button:has-text("Login")'])
        return cpf and senha and btn
    except Exception:
        return False
def page_has_dashboard(page: Page) -> bool:
    try:
        for txt in ["Página inicial", "Pagina inicial", "SICCAU", "Cadastrar RRT"]:
            try:
                if page.get_by_text(txt, exact=False).first.is_visible(timeout=300):
                    return True
            except Exception:
                pass
        return False
    except Exception:
        return False
def login_rejection_message(page: Page) -> str:
    """Return a clear message when the public portal rejects the credentials."""
    try:
        body = normalize_cmp(page.locator("body").inner_text(timeout=1000))
    except Exception:
        return ""
    if "usuario nao encontrado" in body:
        return "Usuario nao encontrado no SICCAU. Confira o login/CPF informado."
    if any(
        text in body
        for text in [
            "senha incorreta",
            "senha invalida",
            "credenciais invalidas",
            "login ou senha invalidos",
            "usuario ou senha invalidos",
        ]
    ):
        return "Login ou senha invalidos no SICCAU. Confira as credenciais informadas."
    return ""
def first_visible(page: Page, selectors: List[str], timeout: int = ACTION_TIMEOUT_MS) -> Optional[Locator]:
    for sel in selectors:
        try:
            loc = page.locator(sel).first
            loc.wait_for(state="visible", timeout=timeout)
            return loc
        except Exception:
            continue
    return None
def click_first(page: Page, selectors: List[str], timeout: int = ACTION_TIMEOUT_MS, required: bool = True) -> bool:
    loc = first_visible(page, selectors, timeout=timeout)
    if not loc:
        if required:
            raise RuntimeError(f"Elemento não encontrado: {selectors}")
        return False
    for _ in range(3):
        try:
            loc.scroll_into_view_if_needed(timeout=timeout)
        except Exception:
            pass
        for method in [
            lambda: loc.click(timeout=timeout),
            lambda: loc.click(timeout=timeout, force=True),
            lambda: loc.evaluate("el => el.click()"),
        ]:
            try:
                method()
                return True
            except Exception:
                pass
        try:
            page.wait_for_timeout(300)
        except Exception:
            pass
    if required:
        raise RuntimeError(f"Não consegui clicar em: {selectors}")
    return False
def _action_timeout(timeout: int, required: bool) -> int:
    return timeout if required else min(timeout, OPTIONAL_ACTION_TIMEOUT_MS)
def fill_first(page: Page, selectors: List[str], value: str, timeout: int = ACTION_TIMEOUT_MS, required: bool = True) -> bool:
    action_timeout = _action_timeout(timeout, required)
    loc = first_visible(page, selectors, timeout=action_timeout)
    if not loc:
        if required:
            raise RuntimeError(f"Campo não encontrado: {selectors}")
        return False
    try:
        loc.scroll_into_view_if_needed(timeout=action_timeout)
    except Exception:
        pass
    try:
        loc.click(timeout=action_timeout)
    except Exception:
        pass
    try:
        loc.fill(str(value), timeout=action_timeout)
        return True
    except Exception:
        pass
    try:
        loc.evaluate(
            "(el, v) => { el.value=v; el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); }",
            str(value),
        )
        return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Não consegui preencher: {selectors}")
    return False
def fill_first_force(page: Page, selectors: List[str], value: str, timeout: int = ACTION_TIMEOUT_MS, required: bool = True) -> bool:
    """Preenche campo Angular por selector e força eventos input/change/blur."""
    action_timeout = _action_timeout(timeout, required)
    loc = first_visible(page, selectors, timeout=action_timeout)
    if not loc:
        if required:
            raise RuntimeError(f"Campo não encontrado: {selectors}")
        return False
    try:
        loc.scroll_into_view_if_needed(timeout=action_timeout)
    except Exception:
        pass
    value = str(value or "")
    for action in [
        lambda: loc.click(timeout=action_timeout),
        lambda: loc.fill(value, timeout=action_timeout),
        lambda: loc.evaluate("""
            (el, v) => {
              el.focus();
              el.value = '';
              el.dispatchEvent(new Event('input', {bubbles:true}));
              el.value = v;
              el.dispatchEvent(new Event('input', {bubbles:true}));
              el.dispatchEvent(new Event('change', {bubbles:true}));
              el.dispatchEvent(new Event('blur', {bubbles:true}));
            }
        """, value),
    ]:
        try:
            action()
        except Exception:
            pass
    try:
        current = loc.input_value(timeout=1500)
        if normalize_spaces(current) or not value:
            return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Não consegui preencher: {selectors}")
    return False
def fill_first_verified(
    page: Page,
    selectors: List[str],
    value: str,
    timeout: int = ACTION_TIMEOUT_MS,
    required: bool = True,
    field_name: str = "campo",
) -> bool:
    """Preenche input Angular e confirma lendo o valor real de volta."""
    action_timeout = _action_timeout(timeout, required)
    loc = first_visible(page, selectors, timeout=action_timeout)
    if not loc:
        if required:
            raise RuntimeError(f"Campo de {field_name} não encontrado.")
        return False
    expected = str(value or "")
    try:
        loc.scroll_into_view_if_needed(timeout=action_timeout)
    except Exception:
        pass
    def current_value() -> str:
        try:
            return str(loc.input_value(timeout=1500) or "")
        except Exception:
            try:
                return str(loc.evaluate("el => el.value || ''") or "")
            except Exception:
                return ""
    actions = [
        lambda: loc.click(timeout=action_timeout),
        lambda: loc.fill(expected, timeout=action_timeout),
        lambda: loc.evaluate(
            """
            (el, v) => {
              el.focus();
              const proto = el instanceof HTMLTextAreaElement
                ? HTMLTextAreaElement.prototype
                : HTMLInputElement.prototype;
              const setter = Object.getOwnPropertyDescriptor(proto, 'value')?.set;
              if (setter) {
                setter.call(el, '');
                el.dispatchEvent(new Event('input', {bubbles:true}));
                setter.call(el, v);
              } else {
                el.value = v;
              }
              el.dispatchEvent(new Event('input', {bubbles:true}));
              el.dispatchEvent(new Event('change', {bubbles:true}));
              el.dispatchEvent(new Event('blur', {bubbles:true}));
            }
            """,
            expected,
        ),
        lambda: (loc.press("Control+A", timeout=action_timeout), loc.type(expected, timeout=action_timeout, delay=15)),
    ]
    for action in actions:
        try:
            action()
        except Exception:
            pass
        if current_value().strip() == expected.strip():
            return True
    if required:
        raise RuntimeError(f"Não consegui preencher/verificar o campo de {field_name}.")
    return False
def select_first(page: Page, selectors: List[str], text: str, timeout: int = ACTION_TIMEOUT_MS, required: bool = True) -> bool:
    action_timeout = _action_timeout(timeout, required)
    loc = first_visible(page, selectors, timeout=action_timeout)
    if not loc:
        if required:
            raise RuntimeError(f"Select não encontrado: {selectors}")
        return False
    try:
        loc.scroll_into_view_if_needed(timeout=action_timeout)
    except Exception:
        pass
    for candidate in option_variants(text):
        for method in [
            lambda c=candidate: loc.select_option(label=c, timeout=action_timeout),
            lambda c=candidate: loc.select_option(value=c, timeout=action_timeout),
        ]:
            try:
                method()
                return True
            except Exception:
                pass
    # fuzzy fallback
    try:
        target = normalize_cmp(text)
        options = loc.locator("option")
        for i in range(options.count()):
            opt = options.nth(i)
            opt_text = normalize_cmp(opt.inner_text())
            opt_val  = opt.get_attribute("value") or ""
            if target and (target in opt_text or target in normalize_cmp(opt_val)):
                try:
                    loc.select_option(value=opt_val, timeout=action_timeout)
                except Exception:
                    loc.select_option(label=opt.inner_text(), timeout=action_timeout)
                return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Não consegui selecionar '{text}' em {selectors}")
    return False
def select_first_force(page: Page, selectors: List[str], text: str, timeout: int = ACTION_TIMEOUT_MS, required: bool = True) -> bool:
    """Seleciona em <select> Angular por texto visível, aceitando acentos/maiúsculas."""
    action_timeout = _action_timeout(timeout, required)
    loc = first_visible(page, selectors, timeout=action_timeout)
    if not loc:
        if required:
            raise RuntimeError(f"Select não encontrado: {selectors}")
        return False
    try:
        loc.scroll_into_view_if_needed(timeout=action_timeout)
    except Exception:
        pass
    if select_first(page, selectors, text, timeout=action_timeout, required=False):
        return True
    try:
        target = normalize_cmp(text)
        selected = loc.evaluate(r"""
            (el, target) => {
              const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
              const opts = Array.from(el.options || []);
              let best = opts.find(o => norm(o.textContent) === target)
                      || opts.find(o => norm(o.textContent).includes(target) || target.includes(norm(o.textContent)))
                      || opts.find(o => norm(o.value).includes(target));
              if (!best) return false;
              el.value = best.value;
              best.selected = true;
              el.dispatchEvent(new Event('input', {bubbles:true}));
              el.dispatchEvent(new Event('change', {bubbles:true}));
              el.dispatchEvent(new Event('blur', {bubbles:true}));
              return true;
            }
        """, target)
        if selected:
            return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Não consegui selecionar '{text}' em {selectors}")
    return False
def click_button_like(page: Page, texts: List[str], required: bool = True) -> bool:
    """Clica em botão/link por texto, tolerando acentos, elementos Angular e overlays."""
    expanded: List[str] = []
    for text in texts:
        expanded.extend(option_variants(text))
        # variações úteis para o portal: Mínimo/Minimo, Avançar/Avancar, Execução/Execucao
        no_acc = strip_accents(text)
        if no_acc != text:
            expanded.extend(option_variants(no_acc))
    # remove duplicados preservando ordem
    seen = set()
    expanded = [x for x in expanded if not (normalize_cmp(x) in seen or seen.add(normalize_cmp(x)))]
    for text in expanded:
        # Tenta pelo role primeiro (mais confiável quando o botão está semanticamente correto).
        try:
            btn = page.get_by_role("button", name=re.compile(re.escape(text), re.I)).first
            btn.wait_for(state="visible", timeout=2500)
            try:
                btn.scroll_into_view_if_needed(timeout=2500)
            except Exception:
                pass
            try:
                btn.click(timeout=2500)
            except Exception:
                btn.click(timeout=2500, force=True)
            return True
        except Exception:
            pass
        for sel in [f'button:has-text("{text}")', f'a:has-text("{text}")', f'input[value*="{text}"]', f'[title*="{text}"]']:
            try:
                loc = page.locator(sel).first
                loc.wait_for(state="visible", timeout=2500)
                try:
                    loc.scroll_into_view_if_needed(timeout=2500)
                except Exception:
                    pass
                try:
                    loc.click(timeout=2500)
                except Exception:
                    loc.click(timeout=2500, force=True)
                return True
            except Exception:
                continue
    # Fallback final: procura texto normalizado no DOM e dispara eventos JS.
    try:
        targets = [normalize_cmp(t) for t in expanded]
        clicked = page.evaluate(r"""
            targets => {
              const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
              const visible = el => {
                const st = window.getComputedStyle(el);
                const r = el.getBoundingClientRect();
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              const els = Array.from(document.querySelectorAll('button,a,input,[role="button"],[title]')).filter(visible);
              for (const el of els) {
                const txt = norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '');
                if (targets.some(t => txt.includes(t))) {
                  el.scrollIntoView({block:'center', inline:'center'});
                  ['mouseover','mousedown','mouseup','click'].forEach(type =>
                    el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                  );
                  return true;
                }
              }
              return false;
            }
        """, targets)
        if clicked:
            return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Botão/link não encontrado: {texts}")
    return False
def select_by_label(page: Page, labels: List[str], option_text: str, required: bool = True) -> bool:
    action_timeout = _action_timeout(ACTION_TIMEOUT_MS, required)
    variants = option_variants(option_text)
    for label in labels:
        try:
            loc = page.get_by_label(label, exact=False).first
            loc.wait_for(state="visible", timeout=action_timeout)
        except Exception:
            continue
        try:
            loc.scroll_into_view_if_needed(timeout=action_timeout)
        except Exception:
            pass
        for candidate in variants:
            for method in [
                lambda c=candidate: loc.select_option(label=c, timeout=action_timeout),
                lambda c=candidate: loc.select_option(value=c, timeout=action_timeout),
            ]:
                try:
                    method()
                    return True
                except Exception:
                    pass
        # fuzzy fallback
        try:
            target = normalize_cmp(option_text)
            options = loc.locator("option")
            for i in range(options.count()):
                opt = options.nth(i)
                opt_text = normalize_cmp(opt.inner_text())
                opt_val  = opt.get_attribute("value") or ""
                if target and (target in opt_text or target in normalize_cmp(opt_val)):
                    try:
                        loc.select_option(value=opt_val, timeout=action_timeout)
                    except Exception:
                        loc.select_option(label=opt.inner_text(), timeout=action_timeout)
                    return True
        except Exception:
            pass
    if required:
        raise RuntimeError(f"Não consegui selecionar '{option_text}' em labels {labels}")
    return False
def fill_by_label(page: Page, labels: List[str], value: str, required: bool = True) -> bool:
    action_timeout = _action_timeout(ACTION_TIMEOUT_MS, required)
    for label in labels:
        try:
            loc = page.get_by_label(label, exact=False).first
            loc.wait_for(state="visible", timeout=action_timeout)
            try:
                loc.scroll_into_view_if_needed(timeout=action_timeout)
            except Exception:
                pass
            try:
                loc.fill(str(value), timeout=action_timeout)
                return True
            except Exception:
                pass
            try:
                loc.evaluate(
                    "(el, v) => { el.value=v; el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); }",
                    str(value),
                )
                return True
            except Exception:
                continue
        except Exception:
            continue
    if required:
        raise RuntimeError(f"Não consegui preencher labels {labels}")
    return False
def set_near_label(page: Page, labels: List[str], value: str, control: str = "input", required: bool = True) -> bool:
    """Preenche input/textarea/select visualmente associado a um rótulo.
    O portal CAU nem sempre usa <label for="...">. Esta função procura o texto do
    rótulo no DOM, acha o controle visível mais próximo na ordem visual/DOM e dispara
    eventos Angular (input/change/blur). Para selects, se o texto informado não existir,
    escolhe o primeiro item real diferente de "Selecione".
    """
    try:
        ok = page.evaluate(r"""
            ({labels, value, control}) => {
              const norm = s => String(s || '')
                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .replace(/\s+/g, ' ').trim().toLowerCase();
              const wanted = (labels || []).map(norm).filter(Boolean);
              const val = String(value || '');
              const isVisible = el => {
                if (!el) return false;
                const st = window.getComputedStyle(el);
                const r = el.getBoundingClientRect();
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              const isControl = el => {
                const tag = (el.tagName || '').toLowerCase();
                const typ = String(el.getAttribute('type') || '').toLowerCase();
                if (typ === 'hidden' || typ === 'button' || typ === 'submit') return false;
                if (el.disabled || el.hasAttribute('disabled')) return false;
                if (control === 'select') return tag === 'select';
                if (control === 'textarea') return tag === 'textarea';
                if (control === 'input') return tag === 'input' || tag === 'textarea';
                return tag === control;
              };
              const setNative = (el, v) => {
                const proto = el.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) desc.set.call(el, v); else el.value = v;
              };
              const fillControl = el => {
                el.scrollIntoView({block:'center', inline:'nearest'});
                el.focus && el.focus();
                if ((el.tagName || '').toLowerCase() === 'select') {
                  const target = norm(val);
                  const opts = Array.from(el.options || []);
                  let opt = opts.find(o => norm(o.textContent) === target)
                         || opts.find(o => target && (norm(o.textContent).includes(target) || target.includes(norm(o.textContent))))
                         || opts.find(o => target && norm(o.value).includes(target));
                  if (!opt) {
                    opt = opts.find(o => {
                      const t = norm(o.textContent || o.value);
                      return o.value !== '' && t && !/^selecione/.test(t) && !/^select/.test(t);
                    });
                  }
                  if (!opt) return false;
                  el.value = opt.value;
                  opt.selected = true;
                } else {
                  setNative(el, '');
                  el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'deleteContentBackward'}));
                  setNative(el, val);
                }
                el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'insertText', data:val}));
                el.dispatchEvent(new Event('change', {bubbles:true}));
                el.dispatchEvent(new Event('blur', {bubbles:true}));
                return true;
              };
              const controls = Array.from(document.querySelectorAll('input,select,textarea')).filter(el => isVisible(el) && isControl(el));
              const labelNodes = Array.from(document.querySelectorAll('label,span,div,p,b,strong,small,td,th'))
                .filter(el => isVisible(el))
                .filter(el => !el.querySelector('input,select,textarea'))
                .map((el, idx) => ({el, idx, text: norm(el.textContent || el.innerText || '')}))
                .filter(x => x.text && x.text.length <= 120 && wanted.some(w => x.text.includes(w)));
              let best = null;
              for (const lab of labelNodes) {
                const lr = lab.el.getBoundingClientRect();
                controls.forEach((ctrl, cidx) => {
                  const cr = ctrl.getBoundingClientRect();
                  const afterDom = !!(lab.el.compareDocumentPosition(ctrl) & Node.DOCUMENT_POSITION_FOLLOWING);
                  const dy = Math.max(0, cr.top - lr.bottom);
                  const sameRowPenalty = Math.abs((cr.top + cr.bottom)/2 - (lr.top + lr.bottom)/2);
                  const dx = Math.abs(cr.left - lr.left);
                  const rightOfLabel = cr.left >= lr.left - 10;
                  const closeVertically = cr.top >= lr.top - 20 && cr.top <= lr.bottom + 120;
                  let score = (afterDom ? 0 : 1200) + dy * 4 + dx * 0.8 + cidx * 0.01;
                  if (!rightOfLabel) score += 250;
                  if (!closeVertically) score += 500;
                  if (sameRowPenalty < 35 && cr.left > lr.right - 20) score -= 80;
                  if (!best || score < best.score) best = {ctrl, score};
                });
              }
              if (best && best.ctrl) return fillControl(best.ctrl);
              return false;
            }
        """, {"labels": labels, "value": str(value or ""), "control": control})
        if ok:
            return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Não consegui preencher controle próximo aos rótulos {labels}")
    return False
def fill_calendar_input_direct(page: Page, selectors: List[str], value: str, required: bool = False) -> bool:
    """Preenche componente <calendar> do SICCAU digitando no input interno.
    Alguns campos de data do portal não têm id/name no <input>; o id fica no
    componente <calendar>. Atribuir value por JS pode deixar o ngModel vazio.
    Por isso este helper prioriza interação real de teclado e só depois usa
    fallback JavaScript com eventos input/change/blur no input e no componente pai.
    """
    if not value:
        return True
    loc = first_visible(page, selectors, timeout=1800)
    if not loc:
        if required:
            raise RuntimeError(f"Campo de data não encontrado: {selectors}")
        return False
    try:
        loc.scroll_into_view_if_needed(timeout=1800)
    except Exception:
        pass
    value = str(value).strip()
    # Caminho mais confiável para bsdatepicker/Angular: simular digitação humana.
    try:
        loc.click(timeout=1800)
        try:
            page.keyboard.press("Control+A")
        except Exception:
            pass
        try:
            page.keyboard.press("Backspace")
        except Exception:
            pass
        loc.type(value, delay=12, timeout=4500)
        page.keyboard.press("Tab")
        wait_small(page, 450)
        try:
            cur = loc.input_value(timeout=900).strip()
            if cur == value:
                return True
        except Exception:
            pass
    except Exception:
        pass
    # Fallback: usa setter nativo e força eventos no input e no calendar ancestral.
    try:
        ok = loc.evaluate(r"""
            (el, v) => {
              const setNative = (node, val) => {
                const proto = node.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) desc.set.call(node, val); else node.value = val;
              };
              el.scrollIntoView({block:'center', inline:'nearest'});
              el.focus && el.focus();
              setNative(el, '');
              el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'deleteContentBackward'}));
              setNative(el, String(v || ''));
              ['keydown','keypress','keyup'].forEach(type => el.dispatchEvent(new KeyboardEvent(type, {bubbles:true, cancelable:true, key:'0'})));
              el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'insertText', data:String(v || '')}));
              el.dispatchEvent(new Event('change', {bubbles:true}));
              el.dispatchEvent(new Event('blur', {bubbles:true}));
              const cal = el.closest('calendar');
              if (cal) {
                cal.dispatchEvent(new Event('input', {bubbles:true}));
                cal.dispatchEvent(new Event('change', {bubbles:true}));
                cal.dispatchEvent(new Event('blur', {bubbles:true}));
              }
              return true;
            }
        """, value)
        wait_small(page, 450)
        if ok:
            try:
                cur = loc.input_value(timeout=900).strip()
                return cur == value or bool(cur)
            except Exception:
                return True
    except Exception:
        pass
    if required:
        raise RuntimeError(f"Não consegui preencher data {value}: {selectors}")
    return False
def _parse_br_date(value: str) -> Optional[datetime]:
    try:
        return datetime.strptime(str(value).strip(), "%d/%m/%Y")
    except Exception:
        return None
def _calendar_has_model_value(page: Page, calendar_id: str) -> bool:
    """Confirma se o componente <calendar> do Angular recebeu valor real."""
    try:
        return bool(page.evaluate(r"""
            id => {
              const cal = document.querySelector(`calendar#${id}`);
              if (!cal) return false;
              const model = String(cal.getAttribute('ng-reflect-model') || '').trim();
              const input = cal.querySelector('input');
              const val = input ? String(input.value || '').trim() : '';
              const invalid = String(cal.className || '').includes('ng-invalid');
              return (!!model || /^\d{2}\/\d{2}\/\d{4}$/.test(val)) && !invalid;
            }
        """, calendar_id))
    except Exception:
        return False
def _force_calendar_angular_value(page: Page, calendar_id: str, value: str) -> bool:
    """Fallback JS para componentes <calendar> do SICCAU.
    Além de preencher o input interno, tenta notificar diretivas Angular/ngx-bootstrap
    guardadas em __ngContext__. Isso é seguro: todas as chamadas ficam isoladas em
    try/catch no navegador e retornam apenas bool.
    """
    if not value:
        return True
    try:
        return bool(page.evaluate(r"""
            ({id, value}) => {
              const cal = document.querySelector(`calendar#${id}`);
              if (!cal) return false;
              const input = cal.querySelector('input');
              if (!input) return false;
              const m = /^([0-3]?\d)\/([0-1]?\d)\/(\d{4})$/.exec(String(value).trim());
              const date = m ? new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]), 12, 0, 0) : value;
              const setNative = (node, val) => {
                const proto = node.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) desc.set.call(node, val); else node.value = val;
              };
              const fire = (node) => {
                if (!node) return;
                try { node.dispatchEvent(new FocusEvent('focus', {bubbles:true})); } catch(e) {}
                try { node.dispatchEvent(new KeyboardEvent('keydown', {bubbles:true, cancelable:true, key:'0'})); } catch(e) {}
                try { node.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'insertText', data:String(value)})); } catch(e) { node.dispatchEvent(new Event('input', {bubbles:true})); }
                try { node.dispatchEvent(new KeyboardEvent('keyup', {bubbles:true, cancelable:true, key:'0'})); } catch(e) {}
                try { node.dispatchEvent(new Event('change', {bubbles:true})); } catch(e) {}
                try { node.dispatchEvent(new Event('blur', {bubbles:true})); } catch(e) {}
              };
              input.scrollIntoView({block:'center', inline:'nearest'});
              input.focus && input.focus();
              setNative(input, ''); fire(input);
              setNative(input, String(value));
              input.setAttribute('value', String(value));
              fire(input); fire(cal);
              const seen = new Set();
              const visit = (obj, depth) => {
                if (!obj || depth > 2) return;
                if ((typeof obj !== 'object' && typeof obj !== 'function') || seen.has(obj)) return;
                seen.add(obj);
                try {
                  // Métodos comuns de ControlValueAccessor / DatePicker.
                  for (const fn of ['writeValue','onChange','propagateChange','viewToModelUpdate','setValue','updateModel']) {
                    if (typeof obj[fn] === 'function') {
                      try { obj[fn](date); } catch(e) {}
                      try { obj[fn](String(value)); } catch(e) {}
                    }
                  }
                  for (const k of ['bsValue','value','model','ngModel','_model']) {
                    if (k in obj) {
                      try { obj[k] = date; } catch(e) {}
                      try { obj[k] = String(value); } catch(e) {}
                    }
                  }
                  for (const ev of ['ngModelChange','bsValueChange','valueChange','update']) {
                    if (obj[ev] && typeof obj[ev].emit === 'function') {
                      try { obj[ev].emit(date); } catch(e) {}
                      try { obj[ev].emit(String(value)); } catch(e) {}
                    }
                  }
                } catch(e) {}
                try {
                  const keys = Object.keys(obj).slice(0, 25);
                  for (const k of keys) {
                    const child = obj[k];
                    if (child && (typeof child === 'object' || typeof child === 'function')) visit(child, depth + 1);
                  }
                } catch(e) {}
              };
              for (const el of [input, cal]) {
                try {
                  const ctx = el.__ngContext__;
                  if (ctx && typeof ctx.length === 'number') {
                    for (let i = 0; i < Math.min(ctx.length, 80); i++) visit(ctx[i], 0);
                  }
                } catch(e) {}
              }
              fire(input); fire(cal);
              return true;
            }
        """, {"id": calendar_id, "value": value}))
    except Exception:
        return False
def _click_date_in_open_datepicker(page: Page, day: int) -> bool:
    """Clica no dia visível do popup bs-datepicker/ngx-bootstrap."""
    day_text = str(int(day))
    selectors = [
        ".bs-datepicker-container .bs-datepicker-body table.days td:not(.disabled) span",
        ".bs-datepicker-container .bs-datepicker-body td:not(.disabled) span",
        ".bs-datepicker .bs-datepicker-body table.days td:not(.disabled) span",
        ".bs-datepicker .bs-datepicker-body td:not(.disabled) span",
        "bs-datepicker-container td:not(.disabled) span",
    ]
    for sel in selectors:
        try:
            loc = page.locator(sel).filter(has_text=re.compile(rf"^\s*{re.escape(day_text)}\s*$")).first
            loc.wait_for(state="visible", timeout=1200)
            loc.click(timeout=1200, force=True)
            wait_small(page, 500)
            return True
        except Exception:
            continue
    return False
def _select_calendar_by_picker(page: Page, calendar_id: str, value: str) -> bool:
    dt = _parse_br_date(value)
    if not dt:
        return False
    try:
        btn = page.locator(f"calendar#{calendar_id} button, calendar#{calendar_id} .input-group-text").first
        btn.scroll_into_view_if_needed(timeout=1200)
        btn.click(timeout=1600, force=True)
        wait_small(page, 600)
    except Exception:
        return False
    # Normalmente o portal abre no mês correto porque o min-date vem de Data de Início.
    # Em casos diferentes, ainda tentamos clicar no dia visível; se não estiver visível,
    # o fallback de digitação/Angular já terá tentado antes.
    return _click_date_in_open_datepicker(page, dt.day)
def ensure_calendar_value(page: Page, calendar_id: str, value: str, required: bool = False) -> bool:
    """Preenche e valida um <calendar id="..."> do SICCAU.
    Ordem das tentativas:
    1) digitação real no input interno;
    2) fallback JS/Angular;
    3) popup do calendário, clicando no dia;
    4) segunda tentativa JS após o clique.
    """
    if not value:
        return True
    selectors = [
        f'calendar#{calendar_id} input',
        f'#{calendar_id} input',
        f'calendar[id="{calendar_id}"] input',
    ]
    fill_calendar_input_direct(page, selectors, value, required=False)
    wait_small(page, 450)
    if _calendar_has_model_value(page, calendar_id):
        return True
    _force_calendar_angular_value(page, calendar_id, value)
    wait_small(page, 700)
    if _calendar_has_model_value(page, calendar_id):
        return True
    _select_calendar_by_picker(page, calendar_id, value)
    wait_small(page, 800)
    if _calendar_has_model_value(page, calendar_id):
        return True
    _force_calendar_angular_value(page, calendar_id, value)
    wait_small(page, 700)
    ok = _calendar_has_model_value(page, calendar_id)
    if not ok and required:
        raise RuntimeError(f"Não consegui validar o calendário {calendar_id} com a data {value}")
    return ok
def fill_contract_details_by_visual_order(page: Page, form: RRTForm) -> bool:
    """Fallback específico para a tela 'Dados do Contrato'.
    Usa a ordem visual da tela para número, datas e valor de honorários.
    Regra atual: preencher Valor do Contrato/Honorários, mas NÃO selecionar
    nem interagir com o campo "Justifique o Valor". A declaração correta
    continua sendo selecionada separadamente: "RRT NORMAL...".
    """
    try:
        return bool(page.evaluate(r"""
            form => {
              const norm = s => String(s || '')
                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .replace(/\s+/g, ' ').trim().toLowerCase();
              const isVisible = el => {
                const st = window.getComputedStyle(el);
                const r = el.getBoundingClientRect();
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              const setNative = (el, v) => {
                const proto = el.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
                const desc = Object.getOwnPropertyDescriptor(proto, 'value');
                if (desc && desc.set) desc.set.call(el, v); else el.value = v;
              };
              const fill = (el, v) => {
                if (!el) return false;
                el.scrollIntoView({block:'center', inline:'nearest'});
                el.focus && el.focus();
                setNative(el, '');
                el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'deleteContentBackward'}));
                setNative(el, String(v || ''));
                el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'insertText', data:String(v||'')}));
                el.dispatchEvent(new Event('change', {bubbles:true}));
                el.dispatchEvent(new Event('blur', {bubbles:true}));
                return true;
              };
              const labelsText = norm(document.body.innerText || '');
              if (!labelsText.includes('numero do contrato') && !labelsText.includes('dados do contrato')) return false;
              const inputs = Array.from(document.querySelectorAll('input'))
                .filter(el => isVisible(el) && !el.disabled && !['hidden','button','submit'].includes(String(el.type||'').toLowerCase()))
                .sort((a,b) => {
                  const ar=a.getBoundingClientRect(), br=b.getBoundingClientRect();
                  return Math.abs(ar.top-br.top) > 8 ? ar.top-br.top : ar.left-br.left;
                });
              // Na tela específica aparecem: número, data celebração, data início, previsão término e valor.
              // Preenche os cinco inputs, mas não toca no select "Justifique o Valor".
              if (inputs.length >= 4) {
                fill(inputs[0], form.numero_contrato);
                fill(inputs[1], form.data_celebracao);
                fill(inputs[2], form.data_inicio);
                fill(inputs[3], form.previsao_termino);
                if (inputs.length >= 5 && form.valor_honorarios) fill(inputs[4], form.valor_honorarios);
              }
              return inputs.length >= 4;
            }
        """, {
            "numero_contrato": form.numero_contrato,
            "data_celebracao": form.data_celebracao,
            "data_inicio": form.data_inicio,
            "previsao_terminino": form.previsao_termino,
            "previsao_termino": form.previsao_termino,
            "valor_honorarios": form.valor_honorarios or "130,68",
        }))
    except Exception:
        return False
def set_valor_zero_e_doacao(page: Page, valor: str = "130,68", required: bool = True) -> bool:
    """Preenche Valor/Honorários sem interagir com a justificativa.
    O nome da função foi mantido para preservar a estrutura da v13, mas a regra
    atual é: valor padrão 130,68 e nenhum clique/seleção no campo
    "Justifique o Valor".
    """
    valor = str(valor or "130,68").strip() or "130,68"
    ok_valor = False
    ok_motivo = False
    # Seletores diretos da subetapa final de dados do contrato.
    try:
        ok_valor = fill_first_force(page, [
            'input#valorContrato', 'input[name="valorContrato"]',
            'input[formcontrolname="valorContrato"]', 'input[id*="valorContrato" i]',
        ], valor, required=False)
    except Exception:
        ok_valor = False
    # Fallback visual/Angular: localiza o input ligado a Valor do Contrato/Honorários
    # e força input/change/blur sem mexer no select de justificativa.
    try:
        ok_js = bool(page.evaluate(r"""
            valor => {
              const norm = s => String(s || '')
                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .replace(/\s+/g, ' ').trim().toLowerCase();
              const visible = el => {
                if (!el) return false;
                const r = el.getBoundingClientRect();
                const st = getComputedStyle(el);
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              const fire = el => {
                el.focus();
                el.value = valor;
                try { el.setAttribute('value', valor); } catch(e) {}
                for (const ev of ['input','change','blur']) {
                  el.dispatchEvent(new Event(ev, {bubbles:true}));
                }
              };
              const direct = Array.from(document.querySelectorAll(
                'input#valorContrato,input[name="valorContrato"],input[formcontrolname="valorContrato"],input[id*="valorContrato" i],input[ng-reflect-name*="valorContrato" i]'
              )).filter(visible);
              if (direct.length) {
                fire(direct[0]);
                return true;
              }
              const labels = Array.from(document.querySelectorAll('label,div,span,strong,b'))
                .filter(visible)
                .filter(el => {
                  const t = norm(el.innerText || el.textContent || '');
                  return t.includes('valor') && (t.includes('contrato') || t.includes('honorarios'));
                });
              const inputs = Array.from(document.querySelectorAll('input[type="text"],input:not([type])')).filter(visible);
              let best = null;
              for (const lab of labels) {
                const lr = lab.getBoundingClientRect();
                for (const inp of inputs) {
                  const ir = inp.getBoundingClientRect();
                  const dy = Math.abs(ir.top - lr.top);
                  const dx = Math.max(0, ir.left - lr.left);
                  const score = dy * 3 + dx;
                  if (!best || score < best.score) best = {inp, score};
                }
              }
              if (best && best.inp && best.score < 900) {
                fire(best.inp);
                return true;
              }
              return false;
            }
        """, valor))
        ok_valor = ok_valor or ok_js
    except Exception:
        pass
    try:
        ok_motivo = bool(page.evaluate(r"""
            () => {
              const visible = el => {
                if (!el) return false;
                const r = el.getBoundingClientRect();
                const st = getComputedStyle(el);
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              const select = Array.from(document.querySelectorAll(
                'select#motivoValorContrato,select[name="motivoValorContrato"],select[ng-reflect-name="motivoValorContrato"]'
              )).find(visible);
              if (!select) return true;
              const options = Array.from(select.options || []);
              const real = options.find(o => {
                const text = String(o.textContent || '').trim().toLowerCase();
                return text && text !== 'selecione' && !String(o.value || '').includes('undefined');
              });
              if (!real) return false;
              select.value = real.value;
              select.selectedIndex = options.indexOf(real);
              real.selected = true;
              for (const ev of ['input','change','blur']) {
                select.dispatchEvent(new Event(ev, {bubbles:true}));
              }
              return true;
            }
        """))
        if not ok_motivo:
            ok_motivo = select_first_force(page, [
                'select#motivoValorContrato',
                'select[name="motivoValorContrato"]',
                'select[ng-reflect-name="motivoValorContrato"]',
            ], "DoaÃ§Ã£o", required=False)
    except Exception:
        ok_motivo = False
    wait_small(page, 500)
    try:
        turn_on_declaracao_doacao(page, required=False)
    except Exception:
        pass
    if required and not ok_valor:
        raise RuntimeError(f"Não consegui preencher Valor/Honorários: {valor}")
    if required and not ok_motivo:
        raise RuntimeError("Nao consegui selecionar Justifique o Valor = Doacao")
    return bool(ok_valor and ok_motivo)
def turn_on_declaracao_doacao(page: Page, required: bool = True) -> bool:
    """Marca a declaração exibida após selecionar Justifique o Valor = Doação.
    A opção normalmente contém texto começando com "Declaro que...". O controle
    pode ser <ui-switch> ou checkbox. O algoritmo prioriza controles abaixo do
    select de justificativa e próximos a textos com "declaro"/"doação".
    """
    wait_until_not_busy(page, 8000)
    wait_small(page, 700)
    try:
        ok = bool(page.evaluate(r"""
            () => {
              const norm = s => String(s || '')
                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                .replace(/\s+/g, ' ').trim().toLowerCase();
              const isVisible = el => {
                if (!el) return false;
                const st = window.getComputedStyle(el);
                const r = el.getBoundingClientRect();
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              const isOn = el => {
                if (!el) return false;
                if ((el.tagName || '').toLowerCase() === 'input') return !!el.checked;
                const model = norm(el.getAttribute('ng-reflect-model'));
                if (model === 'true') return true;
                if (el.getAttribute('aria-checked') === 'true') return true;
                const inner = el.querySelector('span.switch') || el;
                const cls = String(inner.className || '').toLowerCase();
                return cls.includes('checked') || cls.includes('on');
              };
              const clickControl = el => {
                if (!el) return false;
                el.scrollIntoView({block:'center', inline:'nearest'});
                if (isOn(el)) return true;
                const targets = [el.querySelector && el.querySelector('span.switch'), el.querySelector && el.querySelector('small'), el].filter(Boolean);
                for (const target of targets) {
                  ['mouseover','mousedown','mouseup','click'].forEach(type => {
                    try { target.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window})); } catch(e) {}
                  });
                  if ((el.tagName || '').toLowerCase() === 'input') {
                    try { el.checked = true; el.dispatchEvent(new Event('input',{bubbles:true})); el.dispatchEvent(new Event('change',{bubbles:true})); } catch(e) {}
                  }
                  if (isOn(el)) return true;
                }
                return true;
              };
              const select = document.querySelector('select#motivoValorContrato, select[name="motivoValorContrato"]');
              const selectBottom = select ? select.getBoundingClientRect().bottom : 0;
              const controls = Array.from(document.querySelectorAll('ui-switch,input[type="checkbox"]'))
                .filter(isVisible)
                .filter(el => el.getBoundingClientRect().top >= selectBottom - 20)
                .sort((a,b) => {
                  const ar=a.getBoundingClientRect(), br=b.getBoundingClientRect();
                  return Math.abs(ar.top-br.top) > 8 ? ar.top-br.top : ar.left-br.left;
                });
              if (!controls.length) return false;
              // Textos declaratórios visíveis abaixo do select.
              const textNodes = Array.from(document.querySelectorAll('label,span,div,p,b,strong,small,td,th'))
                .filter(isVisible)
                .filter(el => el.getBoundingClientRect().top >= selectBottom - 30)
                .map(el => ({el, text:norm(el.innerText || el.textContent || '')}))
                .filter(x => x.text && x.text.length < 800)
                .filter(x => x.text.includes('declaro'));
              let best = null;
              for (const t of textNodes) {
                const tr = t.el.getBoundingClientRect();
                const ty = (tr.top + tr.bottom) / 2;
                const hasDoacao = t.text.includes('doacao') || norm(document.body.innerText || '').includes('doacao');
                for (const c of controls) {
                  const cr = c.getBoundingClientRect();
                  const cy = (cr.top + cr.bottom) / 2;
                  let score = Math.abs(cy - ty);
                  if (cr.left > tr.left) score += 250;
                  if (!hasDoacao) score += 100;
                  if (!best || score < best.score) best = {control:c, score};
                }
              }
              if (best && best.control && best.score < 300) return clickControl(best.control);
              // Fallback: primeira declaração/switch logo abaixo do bloco do motivo.
              return clickControl(controls[0]);
            }
        """))
        if ok:
            wait_small(page, 700)
            return True
    except Exception:
        pass
    if required:
        raise RuntimeError("Não consegui marcar a declaração da Doação")
    return False
def ensure_previsao_termino_strong(page: Page, value: str, required: bool = True) -> bool:
    """Tentativa extra para Previsão de término quando o calendar do CAU recusa valor.
    Usa o campo específico calendar#dataPrevisao e depois checa o input visual.
    """
    if not value:
        return True
    selectors = [
        'calendar#dataPrevisao input',
        'calendar[id="dataPrevisao"] input',
        'label[for="dataPrevisao"] + calendar input',
    ]
    for _ in range(3):
        try:
            loc = first_visible(page, selectors, timeout=1500)
            if loc:
                loc.scroll_into_view_if_needed(timeout=1200)
                loc.click(timeout=1200, force=True)
                try: page.keyboard.press('Control+A')
                except Exception: pass
                try: page.keyboard.press('Backspace')
                except Exception: pass
                try: loc.type(str(value), delay=35, timeout=5000)
                except Exception:
                    try: loc.fill(str(value), timeout=2000)
                    except Exception: pass
                try: page.keyboard.press('Tab')
                except Exception: pass
                wait_small(page, 600)
                try:
                    if str(loc.input_value(timeout=800)).strip() == str(value).strip():
                        return True
                except Exception:
                    pass
        except Exception:
            pass
        _force_calendar_angular_value(page, 'dataPrevisao', value)
        wait_small(page, 600)
        try:
            got = page.evaluate(r"""
                () => {
                  const i = document.querySelector('calendar#dataPrevisao input');
                  return i ? String(i.value || '').trim() : '';
                }
            """)
            if got == str(value).strip() or _calendar_has_model_value(page, 'dataPrevisao'):
                return True
        except Exception:
            pass
    if required:
        raise RuntimeError(f"Não consegui preencher a Previsão de término com {value}")
    return False
def has_visible_required_errors(page: Page) -> bool:
    try:
        return bool(page.evaluate(r"""
            () => {
              const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
              const isVisible = el => {
                const st = window.getComputedStyle(el);
                const r = el.getBoundingClientRect();
                return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
              };
              return Array.from(document.querySelectorAll('body *')).some(el =>
                isVisible(el) && norm(el.textContent || '').includes('campo obrigatorio')
              );
            }
        """))
    except Exception:
        return False
def save_debug(page: Page, prefix: str) -> Dict[str, str]:
    ts = time.strftime("%Y%m%d_%H%M%S")
    result: Dict[str, str] = {}
    for ext, fn in [(".html", lambda p: p.write_text(page.content(), encoding="utf-8")),
                    (".png",  lambda p: page.screenshot(path=str(p), full_page=True))]:
        path = unique_path(OUT_DIR / f"{sanitize_filename(prefix)}_{ts}{ext}")
        try:
            fn(path)
            result[ext[1:]] = str(path)
        except Exception as e:
            result[f"{ext[1:]}_error"] = str(e)
    return result
# ---------------------------------------------------------------------------
# Extração de boleto
# ---------------------------------------------------------------------------
def _barcode_from_linha(raw: str) -> str:
    raw = re.sub(r"\D", "", raw or "")
    if len(raw) == 47:
        return raw[0:3] + raw[3] + raw[32] + raw[33:47] + raw[4:9] + raw[10:20] + raw[21:31]
    if len(raw) == 48:
        return raw[0:11] + raw[12:23] + raw[24:35] + raw[36:47]
    if len(raw) == 44:
        return raw
    return ""
def extract_barcode_like(text: str) -> Dict[str, str]:
    text = text or ""
    for pattern in [
        r"(\d{5}\.?\d{5}\s+\d{5}\.?\d{6}\s+\d{5}\.?\d{6}\s+\d\s+\d{14})",
        r"(\d{11}[-\s]?\d\s+\d{11}[-\s]?\d\s+\d{11}[-\s]?\d\s+\d{11}[-\s]?\d)",
    ]:
        m = re.search(pattern, text)
        if m:
            raw = re.sub(r"\D", "", m.group(1))
            bc  = _barcode_from_linha(raw)
            return {"linha_digitavel": raw if len(raw) in {47, 48} else "", "codigo_barras": bc}
    for raw in sorted(re.findall(r"\b\d{44,48}\b", text), key=len, reverse=True):
        bc = _barcode_from_linha(raw)
        if bc:
            return {"linha_digitavel": raw if len(raw) in {47, 48} else "", "codigo_barras": bc}
    return {"linha_digitavel": "", "codigo_barras": ""}
# ---------------------------------------------------------------------------
# Bot
# ---------------------------------------------------------------------------
class CaurrtBot:
    def __init__(self, playwright: Playwright, headless: bool = False,
                 flow_timeout_min: int = DEFAULT_FLOW_TIMEOUT_MIN,
                 oculto: bool = False):
        self.playwright = playwright
        self.headless = headless
        self.oculto = oculto
        self.flow_timeout_min = flow_timeout_min
        self._flow_deadline: float = 0.0
        self._cpf: str = ""
        self._senha: str = ""
        self._submission_started = False
        self._retification_submission_started = False
        launch_args = list(BROWSER_ARGS)
        launch_headless = bool(headless)
        # Modo oculto híbrido: roda com Chrome real fora da área visível.
        # Isso mantém o visualizador interno de PDF do Chrome ativo, necessário
        # para capturar o boleto real. O headless puro pode abrir apenas a tela
        # "Carregando... Redirecionando para página de impressão..." e impedir
        # a leitura do PDF.
        if oculto:
            launch_headless = False
            launch_args.extend([
                "--window-position=-32000,-32000",
                "--window-size=1280,900",
                "--disable-background-timer-throttling",
                "--disable-renderer-backgrounding",
                "--disable-backgrounding-occluded-windows",
            ])
        self.browser = playwright.chromium.launch(headless=launch_headless, args=launch_args)
        self.context: BrowserContext = self.browser.new_context(accept_downloads=True, viewport={"width": 1280, "height": 900})
        self.context.add_init_script(
            "Object.defineProperty(navigator,'webdriver',{get:()=>undefined});"
        )
        self.context.set_default_timeout(ACTION_TIMEOUT_MS)
        self.context.set_default_navigation_timeout(NAV_TIMEOUT_MS)
        self.page: Page = self.context.new_page()
        self.page.set_default_timeout(ACTION_TIMEOUT_MS)
        self.page.set_default_navigation_timeout(NAV_TIMEOUT_MS)
    # ------------------------------------------------------------------
    # Infraestrutura: sync de página e watchdog
    # ------------------------------------------------------------------
    def _check_deadline(self, step: str = "") -> None:
        """Aborta o fluxo se o timeout global foi ultrapassado."""
        if self._flow_deadline and time.monotonic() > self._flow_deadline:
            raise RuntimeError(
                f"Timeout global de {self.flow_timeout_min} min atingido"
                + (f" na etapa '{step}'" if step else "") + "."
            )
    def _sync_active_page(self) -> bool:
        """
        Detecta quando o SSO fechou self.page e atualiza para a aba ativa.
        Retorna True se houve troca.
        """
        try:
            _ = self.page.url
            return False  # página ainda viva
        except Exception:
            pass
        try:
            pages = self.context.pages
        except Exception:
            return False
        if not pages:
            logger.warning("_sync_active_page: nenhuma aba ativa.")
            return False
        rrt = [p for p in pages if "rrt-profissional" in (p.url or "")]
        new_page = rrt[-1] if rrt else pages[-1]
        logger.info("Aba fechada pelo SSO. Trocando para: %s", new_page.url)
        self.page = new_page
        self.page.set_default_timeout(ACTION_TIMEOUT_MS)
        self.page.set_default_navigation_timeout(NAV_TIMEOUT_MS)
        return True
    def _session_watchdog(self) -> None:
        """
        Se a sessão expirou (formulário de login visível), faz re-login.
        Chamado antes de cada etapa crítica.
        """
        self._sync_active_page()
        if page_contains_login_form(self.page) and not page_has_dashboard(self.page):
            logger.warning("Sessão expirada detectada — fazendo re-login automático.")
            self._do_login(self._cpf, self._senha)
    def close(self) -> None:
        for obj, name in [(self.context, "contexto"), (self.browser, "navegador")]:
            try:
                obj.close()
            except Exception as e:
                logger.warning("Erro ao fechar %s: %s", name, e)
    # ------------------------------------------------------------------
    # Login
    # ------------------------------------------------------------------
    def _do_login(self, cpf: str, senha: str, retry_on_return: bool = True) -> None:
        """Executa o login SSO e retorna ao portal RRT."""
        if not str(cpf or "").strip() or not str(senha or "").strip():
            raise RuntimeError("Login e senha são obrigatórios para acessar o SICCAU.")
        self._sync_active_page()
        self.page.goto(URL_PORTAL, wait_until="domcontentloaded")
        wait_until_not_busy(self.page, 15000)
        wait_small(self.page, 1200)
        if page_has_dashboard(self.page) and not page_contains_login_form(self.page):
            logger.info("Sessão já autenticada.")
            return
        logger.info("Credenciais recebidas: login informado=%s; senha informada=%s.", bool(cpf), bool(senha))
        cpf_selectors = [
            'input#inputCpfCnpj', 'input[name="cpfCnpj"]', 'input[placeholder*="CPF" i]',
            'input#inputCpf', 'input[name*="cpf" i]', 'input[id*="cpf" i]',
            'input[name*="login" i]', 'input[type="text"]',
        ]
        senha_selectors = [
            'input#inputSenha', 'input[name="senha"]', 'input[name*="senha" i]', 'input[id*="senha" i]',
            'input[type="password"]',
        ]
        # Aguarda campos de login
        for sel in cpf_selectors:
            try:
                self.page.locator(sel).first.wait_for(state="visible", timeout=10000)
                break
            except Exception:
                continue
        try:
            fill_first_verified(self.page, cpf_selectors, cpf, required=True, field_name="CPF/CNPJ")
            fill_first_verified(self.page, senha_selectors, senha, required=True, field_name="senha")
        except Exception as exc:
            debug = save_debug(self.page, "login_campos_nao_preenchidos")
            raise RuntimeError(f"Não consegui preencher o login do SICCAU: {exc}; debug={debug}") from exc
        click_button_like(self.page, ["Acessar", "Entrar", "Login"], required=False)
        logger.info("Aguardando SSO processar login...")
        def raise_if_login_rejected() -> None:
            message = login_rejection_message(self.page)
            if message:
                debug = save_debug(self.page, "login_rejeitado")
                raise RuntimeError(f"{message} debug={debug}")
        deadline = time.monotonic() + 40
        while time.monotonic() < deadline:
            try:
                self.page.wait_for_load_state("networkidle", timeout=5000)
            except Exception:
                pass
            # FIX: sincroniza página após cada tick (SSO pode fechar a aba)
            self._sync_active_page()
            raise_if_login_rejected()
            if page_has_dashboard(self.page) and not page_contains_login_form(self.page):
                logger.info("Login concluído.")
                return
            if not page_contains_login_form(self.page):
                break
            try:
                self.page.wait_for_timeout(500)
            except Exception:
                self._sync_active_page()
        wait_until_not_busy(self.page, 10000)
        self._sync_active_page()
        raise_if_login_rejected()
        # SSO pode ter parado em acesso.caubr.gov.br — navega de volta
        try:
            current = self.page.url
        except Exception:
            current = ""
        if "rrt-profissional" not in current:
            logger.info("Pós-login URL: %s — voltando ao portal.", current)
            self.page.goto(URL_PORTAL, wait_until="domcontentloaded")
            try:
                self.page.wait_for_load_state("networkidle", timeout=18000)
            except Exception:
                pass
            wait_until_not_busy(self.page, 15000)
            wait_small(self.page, 2000)
        # Espera final
        deadline2 = time.monotonic() + 20
        while time.monotonic() < deadline2:
            self._sync_active_page()
            wait_until_not_busy(self.page, 4000)
            raise_if_login_rejected()
            if page_has_dashboard(self.page) and not page_contains_login_form(self.page):
                logger.info("Login concluído (espera final).")
                return
            try:
                self.page.wait_for_timeout(500)
            except Exception:
                self._sync_active_page()
        if retry_on_return and page_contains_login_form(self.page) and not page_has_dashboard(self.page):
            logger.info("SICCAU voltou ao formulario de login apos SSO; tentando login novamente uma vez.")
            self._do_login(cpf, senha, retry_on_return=False)
            return
        debug = save_debug(self.page, "login_nao_concluido")
        raise RuntimeError(f"Login não foi concluído; formulário de acesso ainda visível. debug={debug}")
    def login(self, cpf: str, senha: str) -> None:
        self._cpf = cpf
        self._senha = senha
        self._do_login(cpf, senha)
    # ------------------------------------------------------------------
    # Navegação até o cadastro
    # ------------------------------------------------------------------
    def _loader_visible(self) -> bool:
        """Detecta o loader global do Angular/CAU ainda visível."""
        selectors = [
            '.modal-loader.show',
            '.modal-loader[style*="display: flex"]',
            '.modal.fade.in.show',
            'loader .modal-loader',
            'div[role="dialog"].modal-loader',
            'svg.lds-rolling',
        ]
        for selector in selectors:
            try:
                if self.page.locator(selector).first.is_visible(timeout=250):
                    return True
            except Exception:
                pass
        return False
    def _router_tem_conteudo(self) -> bool:
        """Retorna True quando o router-outlet já recebeu algum componente real."""
        try:
            return bool(self.page.evaluate(r"""
                () => {
                  const outlet = document.querySelector('router-outlet');
                  if (!outlet) return true;
                  let node = outlet.nextElementSibling;
                  while (node) {
                    const tag = (node.tagName || '').toLowerCase();
                    if (tag && !['script', 'style'].includes(tag)) return true;
                    node = node.nextElementSibling;
                  }
                  return false;
                }
            """))
        except Exception:
            return True
    def _cadastro_shell_preso(self) -> bool:
        """Identifica o caso visto no log: URL de cadastro, loader visível e SPA sem tela renderizada."""
        try:
            url = self.page.url or ""
        except Exception:
            url = ""
        controles = self._visible_controls_snapshot(10)
        body = normalize_cmp(self._body_text())
        return (
            "/rrt/" in url and "/incluir" in url
            and self._loader_visible()
            and not controles
            and (not body or body == "cau/br" or len(body) < 30)
            and not self._router_tem_conteudo()
        )
    def _esperar_cadastro_renderizado(self, tipo_rrt: str, timeout_ms: int = CADASTRO_LOAD_TIMEOUT_MS) -> str:
        """
        Aguarda a tela de cadastro realmente renderizar.
        O portal às vezes fica somente no shell Angular (/rrt/2/incluir com spinner),
        sem formulário e sem controles visíveis. Antes esta situação era tratada como
        etapa desconhecida e o script seguia para vincular atividades. Agora o bot
        espera mais, recarrega a rota uma vez e só continua quando uma etapa real é
        detectada.
        """
        expected = {"intro_minimo", "intro_simples", "pre_requisito", "contratante", "contrato"}
        deadline = time.monotonic() + timeout_ms / 1000
        last_step = "desconhecida"
        reload_done = False
        direct_done = False
        last_log = 0.0
        while time.monotonic() < deadline:
            self._check_deadline("abrir cadastro")
            self._sync_active_page()
            last_step = self._current_step()
            if last_step in expected:
                return last_step
            if last_step == "login":
                self._session_watchdog()
            now = time.monotonic()
            if now - last_log > 6:
                logger.info(
                    "Aguardando cadastro renderizar: etapa=%s url=%s loader=%s controles=%s",
                    last_step, self.page.url, self._loader_visible(), len(self._visible_controls_snapshot(15))
                )
                last_log = now
            if self._cadastro_shell_preso() and not reload_done and now > deadline - (timeout_ms / 1000) + 18:
                logger.warning("Cadastro abriu só com shell/loader. Recarregando a rota atual: %s", self.page.url)
                debug = save_debug(self.page, f"cadastro_loader_preso_antes_reload_{tipo_rrt}")
                logger.info("Debug antes do reload: %s", debug)
                try:
                    self.page.reload(wait_until="domcontentloaded", timeout=NAV_TIMEOUT_MS)
                except Exception:
                    try:
                        self.page.goto(self.page.url, wait_until="domcontentloaded", timeout=NAV_TIMEOUT_MS)
                    except Exception:
                        pass
                reload_done = True
                # Dá um bloco extra de tempo para a SPA reconstruir a tela depois do reload.
                deadline = max(deadline, time.monotonic() + CADASTRO_RELOAD_TIMEOUT_MS / 1000)
                wait_small(self.page, 2000)
                continue
            # Se o clique no menu não mudou a rota, usa fallback direto para a rota conhecida.
            try:
                url = self.page.url or ""
            except Exception:
                url = ""
            if not direct_done and "/incluir" not in url and now > deadline - (timeout_ms / 1000) + 12:
                rota = "rrt/1/incluir" if tipo_rrt == "simples" else "rrt/2/incluir"
                destino = URL_PORTAL.rstrip("/") + "/" + rota
                logger.warning("Menu não abriu a rota de cadastro. Navegando diretamente para %s", destino)
                try:
                    self.page.goto(destino, wait_until="domcontentloaded", timeout=NAV_TIMEOUT_MS)
                except Exception:
                    pass
                direct_done = True
                wait_small(self.page, 2000)
                continue
            wait_small(self.page, 700)
        return last_step
    def _click_avancar_intro(self, rotulo: str = "RRT") -> None:
        """Clica no Avançar da tela informativa inicial do RRT.
        O SICCAU mostra uma tela introdutória tanto no RRT Mínimo quanto no
        RRT Simples. A versão anterior só tratava explicitamente a introdução
        do mínimo; por isso, no RRT Simples, o texto "Atividades Contratadas"
        da introdução era confundido com a etapa real de contrato/atividades.
        """
        logger.info("Tela introdutória do %s detectada; clicando em Avançar.", rotulo)
        wait_until_not_busy(self.page, 8000)
        clicked = False
        try:
            btn = self.page.get_by_role("button", name=re.compile(r"^\s*Avan[cç]ar\s*$", re.I)).first
            btn.wait_for(state="visible", timeout=8000)
            try:
                btn.scroll_into_view_if_needed(timeout=2000)
            except Exception:
                pass
            try:
                btn.click(timeout=8000)
            except Exception:
                btn.click(timeout=8000, force=True)
            clicked = True
        except Exception:
            pass
        if not clicked:
            try:
                btn = self.page.locator("button").filter(has_text=re.compile(r"^\s*Avan[cç]ar\s*$", re.I)).last
                btn.wait_for(state="visible", timeout=8000)
                try:
                    btn.scroll_into_view_if_needed(timeout=2000)
                except Exception:
                    pass
                try:
                    btn.click(timeout=8000)
                except Exception:
                    btn.click(timeout=8000, force=True)
                clicked = True
            except Exception:
                pass
        if not clicked:
            raise RuntimeError(
                f"A tela introdutória do {rotulo} apareceu, mas não consegui clicar no botão Avançar. "
                f"Controles={self._visible_controls_snapshot(40)}"
            )
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, STEP_WAIT_MS)
    def _click_avancar_intro_minimo(self) -> None:
        """Compatibilidade: clica no Avançar da tela informativa inicial do RRT Mínimo."""
        self._click_avancar_intro("RRT Mínimo")
    def _click_avancar_intro_simples(self) -> None:
        """Clica no Avançar da tela informativa inicial do RRT Simples."""
        self._click_avancar_intro("RRT Simples")
    def open_cadastro(self, tipo_rrt: str) -> None:
        self._session_watchdog()
        wait_until_not_busy(self.page, 15000)
        wait_small(self.page, 800)
        if not page_has_dashboard(self.page):
            raise RuntimeError("Painel principal do CAU não apareceu após o login.")
        click_button_like(self.page, ["RRT"], required=False)
        wait_small(self.page, 400)
        click_button_like(self.page, ["Cadastrar RRT"], required=False)
        wait_small(self.page, 700)
        alvo = ["RRT Simples"] if tipo_rrt == "simples" else ["RRT Mínimo", "RRT Minimo"]
        clicked_tipo = click_button_like(self.page, alvo, required=False)
        if not clicked_tipo:
            for txt in alvo:
                try:
                    self.page.get_by_text(txt, exact=False).first.click(timeout=5000)
                    clicked_tipo = True
                    break
                except Exception:
                    pass
        wait_small(self.page, STEP_WAIT_MS)
        step = self._esperar_cadastro_renderizado(tipo_rrt)
        logger.info("Cadastro renderizado/detectado: etapa=%s | url=%s", step, self.page.url)
        if step == "intro_minimo":
            self._click_avancar_intro_minimo()
            step = self._wait_for_step(["pre_requisito", "contratante", "contrato"], timeout_ms=30000)
            logger.info("Etapa após Avançar da introdução do RRT Mínimo: %s | url=%s", step, self.page.url)
        elif step == "intro_simples":
            self._click_avancar_intro_simples()
            step = self._wait_for_step(["pre_requisito", "contratante", "contrato"], timeout_ms=30000)
            logger.info("Etapa após Avançar da introdução do RRT Simples: %s | url=%s", step, self.page.url)
        if step not in {"pre_requisito", "contratante", "contrato"}:
            debug = save_debug(self.page, f"cadastro_nao_renderizou_{tipo_rrt}")
            if self._cadastro_shell_preso():
                raise RuntimeError(
                    "O portal CAU ficou preso no carregador do cadastro sem renderizar o formulário. "
                    "A rota foi recarregada automaticamente, mas continuou sem controles visíveis. "
                    f"Debug={debug}"
                )
            raise RuntimeError(
                "Não consegui abrir a tela de cadastro do RRT. "
                f"Etapa detectada: {step}; url={self.page.url}; debug={debug}; "
                f"controles={self._visible_controls_snapshot(40)}"
            )
    # ------------------------------------------------------------------
    # Detecção de etapa atual
    # ------------------------------------------------------------------
    def _body_text(self) -> str:
        try:
            return normalize_spaces(self.page.locator("body").inner_text(timeout=1500))
        except Exception:
            try:
                return normalize_spaces(self.page.content())
            except Exception:
                return ""
    def _page_has(self, *texts: str) -> bool:
        body = normalize_cmp(self._body_text())
        return any(normalize_cmp(t) in body for t in texts)
    def _has_visible(self, selectors: List[str], timeout_ms: int = 250) -> bool:
        """Retorna True se algum seletor existir e estiver visível."""
        for selector in selectors:
            try:
                loc = self.page.locator(selector).first
                if loc.count() and loc.is_visible(timeout=timeout_ms):
                    return True
            except Exception:
                pass
        return False
    def _is_intro_minimo_page(self) -> bool:
        """Detecta a página informativa inicial do RRT Mínimo, que tem só o botão Avançar."""
        body = normalize_cmp(self._body_text())
        if not ("rrt minimo" in body and "o rrt minimo so e valido" in body):
            return False
        if not ("cadastrar rrt minimo" in body or "rrt de atividade tecnica" in body):
            return False
        # A tela introdutória possui botão Avançar, mas ainda não possui os campos reais
        # da etapa de pré-requisito/participação. Sem este caso o robô fica esperando
        # campos que só aparecem depois do primeiro Avançar.
        if self._has_visible([
            'ui-switch[id^="declaracao-"]',
            'select#inputParticipacaoTecnica',
            'select[name="participacaoTecnica"]',
        ]):
            return False
        try:
            btn = self.page.get_by_role("button", name=re.compile(r"^\s*Avan[cç]ar\s*$", re.I)).first
            btn.wait_for(state="visible", timeout=500)
            return True
        except Exception:
            pass
        try:
            return bool(self.page.locator("button").filter(has_text=re.compile(r"^\s*Avan[cç]ar\s*$", re.I)).first.is_visible(timeout=500))
        except Exception:
            return False
    def _is_intro_simples_page(self) -> bool:
        """Detecta a página informativa inicial do RRT Simples.
        Importante: essa tela contém textos como "Atividades Contratadas" no
        parágrafo explicativo, mas ainda não possui os selects reais de grupo e
        atividade. Portanto ela precisa ser detectada antes da etapa "contrato".
        """
        body = normalize_cmp(self._body_text())
        if "rrt simples" not in body:
            return False
        if not (
            "modalidade de rrt simples" in body
            or "quando constituir-se de uma ou mais atividades tecnicas" in body
            or "cadastrar rrt simples" in body
        ):
            return False
        # Se já apareceram os controles da etapa de participação, não é mais a introdução.
        if self._has_visible([
            'ui-switch[id^="declaracao-"]',
            'select#inputParticipacaoTecnica',
            'select[name="participacaoTecnica"]',
        ]):
            return False
        # Se já existem selects reais de atividade, também não é introdução.
        if self._has_visible([
            'select#grupo_atividades0',
            'select[ng-reflect-name^="grupo_atividades"]',
            'select#atuacaoAtividadeServico0',
            'select[ng-reflect-name^="atuacaoAtividadeServico"]',
        ]):
            return False
        try:
            btn = self.page.get_by_role("button", name=re.compile(r"^\s*Avan[cç]ar\s*$", re.I)).first
            btn.wait_for(state="visible", timeout=500)
            return True
        except Exception:
            pass
        try:
            return bool(self.page.locator("button").filter(has_text=re.compile(r"^\s*Avan[cç]ar\s*$", re.I)).first.is_visible(timeout=500))
        except Exception:
            return False
    def _is_pre_requisito_page(self) -> bool:
        """Detecta a primeira aba sem confundir com textos de resumo/finalização.
        A tela final também exibe "Forma de Participação" no quadro-resumo do
        contrato. Versões anteriores confundiam esse texto com a primeira etapa e
        voltavam a procurar "Salvar e Avançar", embora o botão correto fosse
        "Concluir Cadastro RRT".
        """
        # Se já existe resumo do contrato e botão de conclusão, não é pré-requisito.
        try:
            if self._is_finalizar_contrato_page():
                return False
        except Exception:
            pass
        if self._has_visible([
            'ui-switch[id^="declaracao-"]',
            'select#inputParticipacaoTecnica',
            'select[name="participacaoTecnica"]',
        ]):
            return True
        # Evita usar apenas "Forma de Participação": esse texto aparece no resumo
        # final do contrato. Exige termos característicos da aba inicial.
        return self._page_has("Escolha a Identificação do RRT",
                              "Escolha a Identificacao do RRT",
                              "Processo de Fiscalização",
                              "Processo de Fiscalizacao")
    def _is_contrato_basico_page(self) -> bool:
        """Detecta a subetapa final de Dados do Contrato (número, datas, valor).
        O portal pode reabrir diretamente nesta subetapa quando existe um rascunho
        iniciado. Nesse caso não aparecem campos de endereço/atividades; aparecem
        apenas numeroContrato, valorContrato e motivoValorContrato. A versão anterior
        chamava isso de 'desconhecida' e abortava ainda em open_cadastro.
        Esta detecção é propositalmente redundante: usa seletor visível, presença
        no DOM, texto da tela e snapshot de controles. Isso evita a regressão de
        2026-05-12, quando a página já estava em Dados do Contrato, mas o robô
        abortou como se o cadastro não tivesse renderizado.
        """
        selectors = [
            'input#numeroContrato', 'input[name="numeroContrato"]',
            'input#valorContrato', 'input[name="valorContrato"]',
            'select#motivoValorContrato', 'select[name="motivoValorContrato"]',
        ]
        if self._has_visible(selectors):
            return True
        try:
            found = self.page.evaluate(r"""
                (selectors) => selectors.some(sel => {
                    const el = document.querySelector(sel);
                    if (!el) return false;
                    const rect = el.getBoundingClientRect();
                    const st = window.getComputedStyle(el);
                    return st.display !== 'none' && st.visibility !== 'hidden' && rect.width > 0 && rect.height > 0;
                })
            """, selectors)
            if found:
                return True
        except Exception:
            pass
        try:
            ids = {str(c.get('id','')).lower() for c in self._visible_controls_snapshot(80)}
            names = {str(c.get('name','')).lower() for c in self._visible_controls_snapshot(80)}
            joined = ' '.join(ids | names)
            if any(k in joined for k in ['numerocontrato', 'valorcontrato', 'motivovalorcontrato']):
                return True
        except Exception:
            pass
        body = normalize_cmp(self._body_text())
        if ("dados do contrato" in body and ("numero do contrato" in body or "número do contrato" in body)):
            return True
        return (
            self._page_has("Número do Contrato", "Numero do Contrato")
            and self._page_has("Valor do Contrato/Honorários", "Valor do Contrato/Honorarios", "Justifique o Valor")
        )
    def _is_contrato_obra_atividades_page(self) -> bool:
        """Detecta a subetapa de obra/serviço e atividades contratadas."""
        if self._has_visible([
            'input#cep0', 'select#pais0', 'select#uf0', 'select#tipoLogradouro0',
            'textarea#logradouro0', 'input#numero0',
            'select#grupo_atividades0', 'select[ng-reflect-name^="grupo_atividades"]',
            'select#atuacaoAtividadeServico0', 'select[ng-reflect-name^="atuacaoAtividadeServico"]',
            'select#tipologia0', 'ui-switch[id^="declaracao_acessibilidade"]',
        ]):
            return True
        return self._page_has("Atividades Contratadas", "Endereço da Obra/Serviço",
                              "Endereco da Obra/Servico", "Escolher Atividades",
                              "Definir Tipologia", "Descrição do Serviço",
                              "Descricao do Servico")
    def _is_finalizar_contrato_page(self) -> bool:
        """Detecta a última aba, onde aparece o resumo e o botão Concluir Cadastro RRT."""
        try:
            body = normalize_cmp(self._body_text())
            has_summary = (
                "contratos cadastrados" in body
                or ("no contrato" in body and "concluir cadastro rrt" in body)
                or ("n contrato" in body and "concluir cadastro rrt" in body)
            )
            try:
                has_button = self.page.get_by_role(
                    "button", name=re.compile(r"Concluir\s+Cadastro\s+RRT", re.I)
                ).first.is_visible(timeout=900)
            except Exception:
                has_button = False
            # A barra de progresso traz o texto "Finalizar Contrato" em todas as
            # telas. A etapa final só existe quando o botão real também aparece.
            return bool(has_button and has_summary)
        except Exception:
            return False
    def _is_contrato_page(self) -> bool:
        """Detecta a aba real de contrato, em qualquer subetapa."""
        return (
            self._is_contrato_obra_atividades_page()
            or self._is_contrato_basico_page()
            or self._is_finalizar_contrato_page()
        )
    def _is_contratante_page(self) -> bool:
        """Detecta a aba do contratante por campos reais; ignora o texto da aba."""
        if self._has_visible([
            'input[placeholder*="Nome/CPF/CNPJ" i]',
            'input[placeholder*="CPF/CNPJ" i]',
            'input[id*="cpf" i]', 'input[id*="cnpj" i]',
            'input[name*="cpf" i]', 'input[name*="cnpj" i]',
            'input[id*="documento" i]', 'input[name*="documento" i]',
        ]):
            return True
        return self._page_has("Novo Contratante", "Nome/CPF/CNPJ",
                              "Documento de Identificação", "Documento de Identificacao",
                              "Nome/Razão Social", "Nome/Razao Social")
    def _current_step(self) -> str:
        if page_contains_login_form(self.page) and not page_has_dashboard(self.page):
            return "login"
        # As telas introdutórias precisam vir antes de "contrato", porque os
        # textos explicativos podem conter palavras como "Atividades Contratadas".
        if self._is_intro_minimo_page():
            return "intro_minimo"
        if self._is_intro_simples_page():
            return "intro_simples"
        if self._is_pre_requisito_page():
            return "pre_requisito"
        if self._is_contratante_page():
            return "contratante"
        if self._is_contrato_page():
            return "contrato"
        return "desconhecida"
    def _visible_controls_snapshot(self, limit: int = 80) -> List[Dict[str, object]]:
        try:
            rows = self.page.evaluate(r"""
                limit => {
                  const isVisible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  return Array.from(document.querySelectorAll('select,input,textarea,button,a,ui-switch,[contenteditable="true"]'))
                    .filter(isVisible)
                    .slice(0, limit)
                    .map(el => ({
                      tag: el.tagName.toLowerCase(),
                      id: el.id || '',
                      name: el.getAttribute('name') || el.getAttribute('ng-reflect-name') || '',
                      type: el.getAttribute('type') || '',
                      disabled: !!(el.disabled || el.hasAttribute('disabled') || el.getAttribute('ng-reflect-is-disabled') === 'true'),
                      text: (el.innerText || el.textContent || el.getAttribute('placeholder') || el.getAttribute('value') || '')
                        .replace(/\s+/g, ' ').trim().slice(0, 120)
                    }));
                }
            """, limit)
            return rows if isinstance(rows, list) else []
        except Exception:
            return []
    def _click_salvar_avancar(self, required: bool = True) -> bool:
        """Clique restrito no botão Salvar e Avançar, evitando clicar antes em links de menu.
        O SICCAU alterna entre botões "Salvar e Avançar" e apenas "Avançar"
        conforme o estado do rascunho. Esta rotina agora procura somente dentro da
        área principal do formulário, para não clicar em itens do menu lateral.
        """
        # Se o portal já avançou para a última aba, não existe mais Salvar e Avançar.
        # Nesse caso o próximo passo correto é Concluir Cadastro RRT.
        try:
            if self._is_finalizar_contrato_page():
                logger.info("Tela final detectada; pulando clique em Salvar e Avançar.")
                return True
        except Exception:
            pass
        patterns = [
            re.compile(r"^\s*Salvar\s+e\s+Avan[cç]ar\s*$", re.I),
            re.compile(r"Salvar\s+e\s+Avan[cç]ar", re.I),
            re.compile(r"^\s*Avan[cç]ar\s*$", re.I),
        ]
        for pat in patterns:
            for role in ("button", "link"):
                try:
                    btn = self.page.get_by_role(role, name=pat).first
                    btn.wait_for(state="visible", timeout=3500)
                    try:
                        btn.scroll_into_view_if_needed(timeout=2000)
                    except Exception:
                        pass
                    try:
                        btn.click(timeout=3500)
                    except Exception:
                        btn.click(timeout=3500, force=True)
                    return True
                except Exception:
                    pass
        # Fallback por JavaScript: procura os botões somente na área central,
        # evitando menu lateral. Também cobre botões cujo texto aparece só no title.
        try:
            clicked = bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const main = document.querySelector('router-outlet')?.parentElement || document.querySelector('main') || document.body;
                  const els = Array.from(main.querySelectorAll('button,a,input,[role="button"],[title]')).filter(visible);
                  const wanted = ['salvar e avancar', 'avancar'];
                  for (const el of els) {
                    const txt = norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '');
                    if (!wanted.some(w => txt === w || txt.includes(w))) continue;
                    // Ignora menu lateral por posição muito à esquerda quando possível.
                    const r = el.getBoundingClientRect();
                    if (r.left < 250 && txt === 'avancar') continue;
                    el.scrollIntoView({block:'center', inline:'center'});
                    ['mouseover','mousedown','mouseup','click'].forEach(type =>
                      el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                    );
                    return true;
                  }
                  return false;
                }
            """))
            if clicked:
                return True
        except Exception:
            pass
        return click_button_like(self.page, ["Salvar e Avançar", "Salvar e Avancar", "Avançar", "Avancar"], required=required)
    def _wait_for_step(self, expected: List[str], timeout_ms: int = 20000) -> str:
        end = time.monotonic() + timeout_ms / 1000
        last = "desconhecida"
        while time.monotonic() < end:
            self._check_deadline("aguarda mudança de etapa")
            self._sync_active_page()
            wait_until_not_busy(self.page, 1200)
            last = self._current_step()
            if last in expected:
                return last
            wait_small(self.page, 400)
        return last
    # ------------------------------------------------------------------
    # Switch helpers
    # ------------------------------------------------------------------
    def _switch_state(self, loc: Locator) -> Optional[str]:
        try:
            state = loc.evaluate(r"""
                el => {
                  const val = s => String(s || '').trim().toLowerCase();
                  const model = val(el.getAttribute('ng-reflect-model'));
                  if (model === 'true') return 'ON';
                  if (model === 'false') return 'OFF';
                  const sw = el.querySelector('span.switch') || el;
                  if ((sw.className || '').toString().toLowerCase().includes('checked')) return 'ON';
                  const bg = (window.getComputedStyle(sw).backgroundColor || '').replace(/\s+/g, '');
                  if (bg.includes('175,175,175') || bg.includes('176,176,176')) return 'OFF';
                  if (bg.includes('97,176,69') || bg.includes('87,158,61') || bg.includes('20,56,93')) return 'ON';
                  const aria = val(el.getAttribute('aria-checked'));
                  if (aria === 'true') return 'ON';
                  if (aria === 'false') return 'OFF';
                  return null;
                }
            """)
            return str(state).upper() if state else None
        except Exception:
            return None
    def _turn_on_switch(self, selector: str, index: int = 0, required: bool = False) -> bool:
        try:
            loc = self.page.locator(selector).nth(index)
            loc.wait_for(state="visible", timeout=6000)
        except Exception:
            if required:
                raise RuntimeError(f"Switch não encontrado: {selector}[{index}]")
            return False
        if self._switch_state(loc) == "ON":
            return True
        def js_click() -> None:
            loc.evaluate(r"""
                el => {
                  const target = el.querySelector('span.switch') || el.querySelector('small') || el;
                  target.scrollIntoView({block:'center', inline:'center'});
                  ['mouseover','mousedown','mouseup','click'].forEach(type => {
                    target.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}));
                  });
                }
            """)
        for _ in range(5):
            clickables = [loc.locator('span.switch').first, loc.locator('small').first, loc]
            for clickable_loc in clickables:
                try:
                    clickable_loc.scroll_into_view_if_needed(timeout=2000)
                except Exception:
                    pass
                try:
                    clickable_loc.click(timeout=2500, force=True)
                except Exception:
                    pass
                wait_small(self.page, 250)
                if self._switch_state(loc) == "ON":
                    return True
            try:
                js_click()
            except Exception:
                pass
            wait_small(self.page, 350)
            if self._switch_state(loc) == "ON":
                return True
            try:
                box = loc.locator('span.switch').first.bounding_box() or loc.bounding_box()
                if box:
                    self.page.mouse.click(box['x'] + box['width'] * 0.25, box['y'] + box['height'] / 2)
                    wait_small(self.page, 350)
                    if self._switch_state(loc) == "ON":
                        return True
            except Exception:
                pass
        if required:
            raise RuntimeError(f"Não consegui ativar switch: {selector}[{index}]; controles={self._visible_controls_snapshot(30)}")
        return False
    def _turn_on_switch_near_text(self, text_pattern: str, required: bool = False) -> bool:
        """Ativa o ui-switch que está visualmente alinhado ao texto informado.
        Usado na Declaração de Tempestividade para escolher a opção correta
        "RRT NORMAL...", sem depender do índice do switch.
        """
        try:
            ok = self.page.evaluate(r"""
                pattern => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const wanted = norm(pattern);
                  const isVisible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const isOn = sw => {
                    const model = norm(sw.getAttribute('ng-reflect-model'));
                    if (model === 'true') return true;
                    if (sw.getAttribute('aria-checked') === 'true') return true;
                    const inner = sw.querySelector('span.switch') || sw;
                    const cls = String(inner.className || '').toLowerCase();
                    return cls.includes('checked') || cls.includes('on');
                  };
                  const texts = Array.from(document.querySelectorAll('body *'))
                    .filter(isVisible)
                    .filter(el => norm(el.innerText || el.textContent || '').includes(wanted));
                  const switches = Array.from(document.querySelectorAll('ui-switch'))
                    .filter(isVisible);
                  if (!texts.length || !switches.length) return false;
                  let best = null;
                  for (const t of texts) {
                    const tr = t.getBoundingClientRect();
                    const tcY = (tr.top + tr.bottom) / 2;
                    for (const sw of switches) {
                      const sr = sw.getBoundingClientRect();
                      const scY = (sr.top + sr.bottom) / 2;
                      let score = Math.abs(scY - tcY);
                      if (sr.left > tr.left) score += 500; // switch normalmente fica à esquerda do texto
                      if (!best || score < best.score) best = {sw, score};
                    }
                  }
                  if (!best || !best.sw || best.score > 180) return false;
                  const sw = best.sw;
                  sw.scrollIntoView({block:'center', inline:'nearest'});
                  if (isOn(sw)) return true;
                  const target = sw.querySelector('span.switch') || sw.querySelector('small') || sw;
                  ['mouseover','mousedown','mouseup','click'].forEach(type =>
                    target.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                  );
                  return true;
                }
            """, text_pattern)
            if ok:
                wait_small(self.page, 500)
                return True
        except Exception:
            pass
        if required:
            raise RuntimeError(f"Não consegui ativar o switch próximo ao texto: {text_pattern}")
        return False
    def _turn_on_declaracao_final_responsabilidade(self, required: bool = False) -> bool:
        """Marca a declaração final antes de clicar em Concluir Cadastro RRT.
        Na tela final do RRT mínimo o portal mostra um switch sem id estável ao
        lado do texto "Declaro para os devidos fins...". Este método localiza o
        switch por proximidade visual com esse texto e também possui fallback para
        o último switch visível imediatamente antes do botão "Concluir Cadastro".
        """
        wait_until_not_busy(self.page, 8000)
        wait_small(self.page, 500)
        try:
            ok = bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const isVisible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const isOn = sw => {
                    if (!sw) return false;
                    if ((sw.tagName || '').toLowerCase() === 'input') return !!sw.checked;
                    const model = norm(sw.getAttribute('ng-reflect-model'));
                    if (model === 'true') return true;
                    if (sw.getAttribute('aria-checked') === 'true') return true;
                    const inner = sw.querySelector('span.switch') || sw;
                    const cls = String(inner.className || '').toLowerCase();
                    const txt = norm(sw.innerText || sw.textContent || '');
                    return cls.includes('checked') || cls.includes('on') || txt === 'on';
                  };
                  const clickSwitch = sw => {
                    if (!sw) return false;
                    sw.scrollIntoView({block:'center', inline:'nearest'});
                    if (isOn(sw)) return true;
                    const targets = [sw.querySelector && sw.querySelector('span.switch'), sw.querySelector && sw.querySelector('small'), sw]
                      .filter(Boolean);
                    for (const target of targets) {
                      ['mouseover','mousedown','mouseup','click'].forEach(type => {
                        try { target.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window})); } catch(e) {}
                      });
                      if ((sw.tagName || '').toLowerCase() === 'input') {
                        try {
                          sw.checked = true;
                          sw.dispatchEvent(new Event('input', {bubbles:true}));
                          sw.dispatchEvent(new Event('change', {bubbles:true}));
                        } catch(e) {}
                      }
                      if (isOn(sw)) return true;
                    }
                    // Alguns ui-switches atualizam o modelo depois do clique; retornar true
                    // aqui evita repetir e desligar acidentalmente o switch.
                    return true;
                  };
                  const bodyText = norm(document.body && document.body.innerText || '');
                  const finalTextPresent = bodyText.includes('declaro para os devidos fins')
                    || bodyText.includes('informacoes cadastradas neste rrt sao verdadeiras')
                    || bodyText.includes('responsabilidade tecnica e civil');
                  if (!finalTextPresent) return false;
                  const switches = Array.from(document.querySelectorAll('ui-switch,input[type="checkbox"]'))
                    .filter(isVisible);
                  if (!switches.length) return false;
                  const textEls = Array.from(document.querySelectorAll('label,span,div,p,b,strong,small,td,th'))
                    .filter(isVisible)
                    .map(el => ({el, text:norm(el.innerText || el.textContent || '')}))
                    .filter(x => x.text && (
                      x.text.includes('declaro para os devidos fins') ||
                      x.text.includes('informacoes cadastradas neste rrt sao verdadeiras') ||
                      x.text.includes('responsabilidade tecnica e civil')
                    ));
                  let best = null;
                  for (const t of textEls) {
                    const tr = t.el.getBoundingClientRect();
                    const ty = (tr.top + tr.bottom) / 2;
                    for (const sw of switches) {
                      const sr = sw.getBoundingClientRect();
                      const sy = (sr.top + sr.bottom) / 2;
                      let score = Math.abs(sy - ty);
                      if (sr.left > tr.left) score += 500; // switch costuma ficar à esquerda do texto
                      if (sr.top > tr.bottom + 80) score += 200;
                      if (!best || score < best.score) best = {sw, score};
                    }
                  }
                  if (best && best.sw && best.score < 260) return clickSwitch(best.sw);
                  // Fallback: se há botão Concluir Cadastro, escolhe o switch visível
                  // mais próximo acima dele. Na tela final, normalmente é o único switch.
                  const buttons = Array.from(document.querySelectorAll('button,a'))
                    .filter(isVisible)
                    .filter(el => norm(el.innerText || el.textContent || '').includes('concluir cadastro'));
                  if (buttons.length) {
                    const br = buttons[0].getBoundingClientRect();
                    const above = switches
                      .map(sw => ({sw, r: sw.getBoundingClientRect()}))
                      .filter(x => x.r.top < br.top + 40)
                      .sort((a,b) => Math.abs(a.r.top - br.top) - Math.abs(b.r.top - br.top));
                    if (above.length) return clickSwitch(above[0].sw);
                  }
                  return clickSwitch(switches[switches.length - 1]);
                }
            """))
            if ok:
                wait_small(self.page, 800)
                return True
        except Exception:
            pass
        if required:
            debug = save_debug(self.page, "declaracao_final_nao_marcada")
            raise RuntimeError(f"Não consegui marcar a declaração final 'Declaro...'; debug={debug}")
        return False
    def _confirmar_rrt_extemporaneo(self, required: bool = False) -> bool:
        """Confirma o modal do CAU quando as datas enquadram a RRT como extemporanea."""
        wait_small(self.page, 500)
        def visible_modals():
            return self.page.locator("modal-container.modal.show").filter(
                has_text=re.compile(r"RRT\s+Extempor", re.I)
            )

        # O portal pode deixar modais anteriores sobrepostos quando uma tentativa
        # anterior foi interrompida. Fechamos somente o modal superior e validamos
        # que ele de fato desapareceu antes de continuar.
        clicked_any = False
        for _ in range(4):
            try:
                modals = visible_modals()
                count_before = modals.count()
            except Exception:
                break
            if count_before == 0:
                return clicked_any
            try:
                modal = modals.nth(count_before - 1)
                modal.wait_for(state="visible", timeout=2000)
                yes = modal.locator('button[title="Sim"]').first
                try:
                    yes.click(timeout=3500)
                except Exception:
                    yes.click(timeout=3500, force=True)
                clicked_any = True
                logger.info("Modal de RRT extemporaneo: clique em Sim enviado.")
                self.page.wait_for_timeout(550)
                remaining = visible_modals().count()
                if remaining < count_before:
                    logger.info("Modal de RRT extemporaneo confirmado.")
                    if remaining:
                        # O SICCAU pode deixar uma cópia visual órfã do mesmo
                        # modal depois que a confirmação válida já foi aceita.
                        # Essa cópia não possui mais handler Angular e bloqueia a
                        # tela. Removê-la do DOM não envia nova confirmação.
                        removed = int(self.page.evaluate(r"""
                            () => {
                              const norm = s => String(s || '')
                                .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                                .replace(/\s+/g, ' ').trim().toLowerCase();
                              let removed = 0;
                              for (const modal of Array.from(document.querySelectorAll('modal-container.modal.show'))) {
                                const text = norm(modal.innerText || modal.textContent || '');
                                if (text.includes('rrt extemporaneo') && text.includes('deseja continuar')) {
                                  modal.remove();
                                  removed += 1;
                                }
                              }
                              if (!document.querySelector('modal-container.modal.show')) {
                                document.querySelectorAll('bs-modal-backdrop,.modal-backdrop').forEach(el => el.remove());
                                document.body.classList.remove('modal-open');
                                document.body.style.removeProperty('padding-right');
                                document.body.style.removeProperty('overflow');
                              }
                              return removed;
                            }
                        """))
                        logger.info("Residuos visuais duplicados do modal removidos: %s.", removed)
                    wait_small(self.page, 900)
                    return True
            except Exception:
                pass
            # Nunca declara sucesso sem que o modal tenha realmente sumido. Isso
            # impede o fluxo de tentar autenticar ainda em Dados do Contrato.
            break
        if required:
            debug = save_debug(self.page, "modal_rrt_extemporaneo_nao_confirmado")
            raise RuntimeError(f"Nao consegui confirmar o modal de RRT extemporaneo; debug={debug}")
        return False
    def _confirmar_novo_contratante(self, required: bool = False) -> bool:
        """Confirma o modal 'Deseja realmente cadastrar o novo contratante?'."""
        wait_small(self.page, 400)
        clicked_any = False
        def has_modal() -> bool:
            try:
                return bool(self.page.evaluate(r"""
                    () => {
                      const norm = s => String(s || '')
                        .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                        .replace(/\s+/g, ' ').trim().toLowerCase();
                      const visible = el => {
                        if (!el) return false;
                        const st = window.getComputedStyle(el);
                        const r = el.getBoundingClientRect();
                        return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                      };
                      return Array.from(document.querySelectorAll('modal-container,.modal.show,.modal-content'))
                        .filter(visible)
                        .some(el => norm(el.innerText || el.textContent || '').includes('cadastrar o novo contratante'));
                    }
                """))
            except Exception:
                return False
        for _ in range(5):
            if not has_modal():
                return clicked_any
            clicked = False
            for sel in [
                'modal-container button[title="Sim"]',
                'modal-container button:has-text("Sim")',
                '.modal.show button[title="Sim"]',
                '.modal.show button:has-text("Sim")',
                'button[title="Sim"]',
                'button:has-text("Sim")',
            ]:
                try:
                    loc = self.page.locator(sel).last
                    loc.wait_for(state="visible", timeout=1200)
                    try:
                        loc.scroll_into_view_if_needed(timeout=800)
                    except Exception:
                        pass
                    loc.click(timeout=2500, force=True)
                    clicked = True
                    clicked_any = True
                    break
                except Exception:
                    pass
            if not clicked:
                break
            logger.info("Modal de novo contratante confirmado.")
            wait_until_not_busy(self.page, 10000)
            wait_small(self.page, 900)
        if required and has_modal():
            debug = save_debug(self.page, "modal_novo_contratante_nao_confirmado")
            raise RuntimeError(f"Nao consegui confirmar o modal de novo contratante; debug={debug}")
        return clicked_any
    def _contratante_existente_carregado(self, documento: str, nome_razao: str = "") -> bool:
        """Detecta se os dados de um contratante existente foram carregados na tela."""
        doc_digits = digits_only(documento)
        name_norm = normalize_cmp(nome_razao)
        if not doc_digits and not name_norm:
            return False
        try:
            robust_loaded = bool(self.page.evaluate(r"""
                ({docDigits, nameNorm}) => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const digits = s => String(s || '').replace(/\D+/g, '');
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const values = Array.from(document.querySelectorAll('input,textarea,select'))
                    .filter(visible)
                    .map(el => [
                      el.value,
                      el.getAttribute('value'),
                      el.options && el.selectedIndex >= 0 ? el.options[el.selectedIndex].text : ''
                    ].filter(Boolean).join(' '))
                    .join(' ');
                  const rawBody = [document.body && document.body.innerText || '', values].join(' ');
                  const body = norm(rawBody);
                  const looksLikeLoadedForm =
                    body.includes('dados pessoais do contratante') ||
                    body.includes('dados de endereco do contratante') ||
                    body.includes('nome/razao social') ||
                    body.includes('nome razao social') ||
                    body.includes('tipo de documento');
                  if (!looksLikeLoadedForm) return false;
                  const bodyDigits = digits(rawBody);
                  const fullDocOk = Boolean(docDigits && bodyDigits.includes(docDigits));
                  const prefix = docDigits ? docDigits.slice(0, 3) : '';
                  const suffix = docDigits ? docDigits.slice(-2) : '';
                  const maskedDocOk = Boolean(docDigits && docDigits.length >= 5 && prefix && suffix &&
                    bodyDigits.includes(prefix) && bodyDigits.includes(suffix));
                  const stop = new Set(['ltda','eireli','me','epp','sa','s','a','para','de','da','do','das','dos','em','com']);
                  const tokens = norm(nameNorm).split(' ')
                    .map(t => t.trim())
                    .filter(t => t.length >= 3 && !stop.has(t));
                  const hits = tokens.filter(t => body.includes(t)).length;
                  const nameOk = Boolean(tokens.length && hits >= Math.min(2, tokens.length));
                  return fullDocOk || nameOk || (maskedDocOk && (nameOk || !tokens.length));
                }
            """, {"docDigits": doc_digits, "nameNorm": name_norm}))
            if robust_loaded:
                return True
        except Exception:
            pass
        if not doc_digits:
            return False
        try:
            return bool(self.page.evaluate(r"""
                docDigits => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const digits = s => String(s || '').replace(/\D+/g, '');
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const body = norm(document.body && document.body.innerText || '');
                  const looksLikeLoadedForm =
                    body.includes('dados pessoais do contratante') ||
                    body.includes('dados de endereco do contratante') ||
                    body.includes('dados de endereço do contratante');
                  if (!looksLikeLoadedForm) return false;
                  return Array.from(document.querySelectorAll('input,textarea'))
                    .filter(visible)
                    .some(el => digits(el.value || el.getAttribute('value') || '').includes(docDigits));
                }
            """, doc_digits))
        except Exception:
            return False
    def _selecionar_contratante_existente(self, documento: str, nome_razao: str) -> bool:
        """Seleciona contratante ja cadastrado pelo autocomplete/lista, sem clicar em Novo Contratante."""
        doc_digits = digits_only(documento)
        name_norm = normalize_cmp(nome_razao)
        if not doc_digits and not name_norm:
            return False
        wait_until_not_busy(self.page, 6000)
        wait_small(self.page, 600)
        deadline = time.monotonic() + 14.0
        while time.monotonic() < deadline:
            try:
                modal_text = self.page.get_by_text(re.compile(r"deseja realmente cadastrar o novo contratante", re.I))
                if modal_text.first.is_visible(timeout=250):
                    self.page.get_by_role("button", name=re.compile(r"^N.*o$", re.I)).first.click(
                        timeout=1800, force=True
                    )
                    logger.info("Modal de novo contratante cancelado durante busca de cliente existente.")
                    wait_until_not_busy(self.page, 6000)
                    wait_small(self.page, 700)
                    continue
            except Exception:
                pass
            try:
                cancelou_modal_novo = bool(self.page.evaluate(r"""
                    () => {
                      const norm = s => String(s || '')
                        .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                        .replace(/\s+/g, ' ').trim().toLowerCase();
                      const visible = el => {
                        if (!el) return false;
                        const st = window.getComputedStyle(el);
                        const r = el.getBoundingClientRect();
                        return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                      };
                      const body = norm(document.body && document.body.innerText || '');
                      if (!body.includes('deseja realmente cadastrar o novo contratante')) return false;
                      const buttons = Array.from(document.querySelectorAll('button,a')).filter(visible);
                      const nao = buttons.find(el => {
                        const txt = norm(el.innerText || el.textContent || '');
                        return txt.includes('nao') || (txt.length <= 4 && txt.startsWith('n') && txt.endsWith('o'));
                      });
                      if (!nao) return false;
                      nao.scrollIntoView({block:'center', inline:'center'});
                      try { nao.click(); }
                      catch (e) {
                        ['mouseover','mousedown','mouseup','click'].forEach(type =>
                          nao.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                        );
                      }
                      return true;
                    }
                """))
                if cancelou_modal_novo:
                    logger.info("Modal de novo contratante cancelado durante busca de cliente existente.")
                    wait_until_not_busy(self.page, 6000)
                    wait_small(self.page, 700)
                    continue
            except Exception:
                pass
            if self._contratante_existente_carregado(documento, nome_razao):
                logger.info("Contratante existente carregado automaticamente pelo SICCAU.")
                return True
            try:
                clicked_text = self.page.evaluate(r"""
                    ({docDigits, nameNorm}) => {
                      const norm = s => String(s || '')
                        .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                        .replace(/\s+/g, ' ').trim().toLowerCase();
                      const digits = s => String(s || '').replace(/\D+/g, '');
                      const visible = el => {
                        if (!el) return false;
                        const st = window.getComputedStyle(el);
                        const r = el.getBoundingClientRect();
                        return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                      };
                      const textOf = el => norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '');
                      const bad = txt =>
                        txt.includes('novo contratante') ||
                        txt.includes('cadastrar novo') ||
                        txt.includes('salvar e avancar') ||
                        txt.includes('salvar e avançar') ||
                        txt.includes('cancelar');
                      const stop = new Set(['ltda','eireli','me','epp','sa','s','a','para','de','da','do','das','dos','em','com']);
                      const nameTokens = norm(nameNorm).split(' ')
                        .map(t => t.trim())
                        .filter(t => t.length >= 3 && !stop.has(t));
                      const minHits = Math.min(2, nameTokens.length);
                      const docPrefix = docDigits ? docDigits.slice(0, 3) : '';
                      const docSuffix = docDigits ? docDigits.slice(-2) : '';
                      const scoreCandidate = txt => {
                        const itemDigits = digits(txt);
                        if (docDigits && itemDigits.includes(docDigits)) return 1000;
                        if (docDigits && docDigits.length >= 5 && docPrefix && docSuffix &&
                            itemDigits.includes(docPrefix) && itemDigits.includes(docSuffix)) return 800;
                        const hits = nameTokens.filter(t => txt.includes(t)).length;
                        if (minHits && hits >= minHits) return 500 + hits;
                        return 0;
                      };
                      const inputs = Array.from(document.querySelectorAll('input'))
                        .filter(visible)
                        .filter(el => {
                          const meta = norm([el.placeholder, el.id, el.name, el.getAttribute('aria-label')].join(' '));
                          return meta.includes('cpf') || meta.includes('cnpj') || meta.includes('documento') || meta.includes('nome');
                        });
                      const anchor = inputs.find(el => digits(el.value || '').includes(docDigits)) || document.activeElement;
                      const anchorRect = anchor && anchor.getBoundingClientRect ? anchor.getBoundingClientRect() : null;
                      const selectors = [
                        'typeahead-container button',
                        'typeahead-container li',
                        'typeahead-container a',
                        'typeahead-container div',
                        '.dropdown-menu button',
                        '.dropdown-menu a',
                        '.dropdown-menu .dropdown-item',
                        '.dropdown-menu li',
                        '.dropdown-menu div',
                        'ngb-typeahead-window *',
                        '.dropdown.show *',
                        '.typeahead *',
                        '.list-group *',
                        '[role="listbox"] [role="option"]',
                        '[role="option"]',
                        '.ng-option',
                        '.autocomplete li',
                        '.ui-autocomplete li',
                        'tbody tr'
                      ].join(',');
                      let candidates = Array.from(document.querySelectorAll(selectors))
                        .filter(visible)
                        .map(el => {
                          const txt = textOf(el);
                          const rect = el.getBoundingClientRect();
                          return {el, txt, rect};
                        })
                        .filter(item => item.txt)
                        .filter(item => {
                          const inPopup = Boolean(item.el.closest('typeahead-container,.dropdown-menu,[role="listbox"],.autocomplete,.ui-autocomplete'));
                          if (anchorRect) {
                            const closeBelowInput =
                              item.rect.top >= anchorRect.top - 40 &&
                              item.rect.top <= anchorRect.bottom + 520 &&
                              item.rect.left >= Math.max(0, anchorRect.left - 80);
                            if (!closeBelowInput && !item.el.closest('tbody') && !inPopup) return false;
                          }
                          item.score = scoreCandidate(item.txt);
                          if (item.score <= 0) return false;
                          if (!bad(item.txt)) return true;
                          const children = Array.from(item.el.querySelectorAll('*')).filter(visible);
                          return children.some(child => {
                            const childText = textOf(child);
                            return childText && !bad(childText) && scoreCandidate(childText) > 0;
                          });
                        });
                      candidates.sort((a, b) => {
                        if (a.score !== b.score) return b.score - a.score;
                        return a.rect.top - b.rect.top;
                      });
                      const item = candidates[0];
                      if (!item) return '';
                      const targetCandidates = [item.el, ...Array.from(item.el.querySelectorAll('a,button,[role="button"],li,div,span'))]
                        .filter(visible)
                        .map(el => {
                          const txt = textOf(el);
                          const rect = el.getBoundingClientRect();
                          return {el, txt, score: scoreCandidate(txt), area: Math.max(1, rect.width * rect.height)};
                        })
                        .filter(t => t.txt && t.score > 0 && !bad(t.txt));
                      targetCandidates.sort((a, b) => {
                        if (a.score !== b.score) return b.score - a.score;
                        return a.area - b.area;
                      });
                      let target = targetCandidates[0] ? targetCandidates[0].el : (item.el.querySelector('a,button,[role="button"]') || item.el);
                      target.scrollIntoView({block:'center', inline:'center'});
                      ['mouseover','mousedown','mouseup','click'].forEach(type =>
                        target.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                      );
                      return item.txt;
                    }
                """, {"docDigits": doc_digits, "nameNorm": name_norm})
                if clicked_text:
                    logger.info("Contratante existente selecionado na lista: %s", clicked_text)
                    wait_until_not_busy(self.page, 10000)
                    wait_small(self.page, 1200)
                    return True
            except Exception:
                pass
            try:
                has_options = self.page.locator(
                    'typeahead-container button, typeahead-container li, typeahead-container div, '
                    '.dropdown-menu .dropdown-item, .dropdown-menu li, '
                    'ngb-typeahead-window *, .dropdown.show *, .typeahead *, .list-group *, '
                    '[role="listbox"] [role="option"], [role="option"], .ng-option'
                ).first.is_visible(timeout=500)
                if has_options:
                    field = self.page.get_by_placeholder("Nome/CPF/CNPJ").first
                    field.press("ArrowDown", timeout=1000)
                    field.press("Enter", timeout=1000)
                    wait_until_not_busy(self.page, 10000)
                    wait_small(self.page, 1200)
                    if self._contratante_existente_carregado(documento, nome_razao):
                        logger.info("Contratante existente selecionado via teclado.")
                        return True
            except Exception:
                pass
            wait_small(self.page, 500)
        return False
    def _avancar_contratante_existente(self, documento: str, nome_razao: str = "") -> None:
        """Avanca a etapa quando o contratante ja cadastrado foi selecionado."""
        wait_until_not_busy(self.page, 10000)
        wait_small(self.page, 700)
        step = self._current_step()
        if step == "contrato":
            logger.info("Contratante existente levou diretamente para Dados do Contrato.")
            return
        if step != "contratante":
            debug = save_debug(self.page, "contratante_existente_etapa_invalida")
            raise RuntimeError(
                "Contratante existente foi selecionado, mas a tela ficou em etapa inesperada. "
                f"Etapa detectada: {step}; debug={debug}; controles={self._visible_controls_snapshot(50)}"
            )
        if not self._contratante_existente_carregado(documento, nome_razao):
            debug = save_debug(self.page, "contratante_existente_nao_carregado")
            raise RuntimeError(
                "O SICCAU indicou um contratante existente, mas os dados nao ficaram carregados na tela. "
                f"debug={debug}; controles={self._visible_controls_snapshot(50)}"
            )
        logger.info("Avancando com contratante existente ja cadastrado.")
        self._click_salvar_avancar(required=True)
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, STEP_WAIT_MS)
        new_step = self._wait_for_step(["contrato", "contratante"], timeout_ms=22000)
        if new_step != "contrato":
            debug = save_debug(self.page, "contratante_existente_nao_avancou")
            raise RuntimeError(
                "Apos selecionar contratante existente, a pagina nao chegou em Dados do Contrato. "
                f"Etapa detectada: {new_step}; debug={debug}; controles={self._visible_controls_snapshot(50)}"
            )
    def _turn_on_rrt_normal_tempestividade(self, required: bool = True) -> bool:
        """Seleciona a declaração de tempestividade correta: a última, RRT NORMAL.
        O texto pode aparecer somente após as datas estarem válidas. Além disso,
        o DOM do CAU nem sempre deixa o texto e o ui-switch no mesmo container.
        Este método tenta primeiro localizar o texto "RRT NORMAL" e, se necessário,
        usa fallback seguro: último switch visível na seção de Declaração de
        Tempestividade.
        """
        wait_until_not_busy(self.page, 8000)
        wait_small(self.page, 500)
        try:
            self.page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        except Exception:
            pass
        wait_small(self.page, 400)
        try:
            ok = self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const isVisible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const isOn = sw => {
                    const model = norm(sw.getAttribute('ng-reflect-model'));
                    if (model === 'true') return true;
                    if (sw.getAttribute('aria-checked') === 'true') return true;
                    const inner = sw.querySelector('span.switch') || sw;
                    const cls = String(inner.className || '').toLowerCase();
                    return cls.includes('checked') || cls.includes('on');
                  };
                  const clickSwitch = sw => {
                    if (!sw) return false;
                    sw.scrollIntoView({block:'center', inline:'nearest'});
                    if (isOn(sw)) return true;
                    const targets = [sw.querySelector('span.switch'), sw.querySelector('small'), sw].filter(Boolean);
                    for (const target of targets) {
                      ['mouseover','mousedown','mouseup','click'].forEach(type =>
                        target.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                      );
                      if (isOn(sw)) return true;
                    }
                    return true;
                  };
                  const switches = Array.from(document.querySelectorAll('ui-switch')).filter(isVisible);
                  if (!switches.length) return false;
                  // 1) Preferência: texto específico da última declaração.
                  const candidates = [];
                  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
                  let node;
                  while (node = walker.nextNode()) {
                    const txt = norm(node.nodeValue || '');
                    if (txt.includes('rrt normal porque nao efetuei entrega dos documentos finais')) {
                      const el = node.parentElement;
                      if (el && isVisible(el)) candidates.push(el);
                    }
                  }
                  if (candidates.length) {
                    let best = null;
                    for (const t of candidates) {
                      const tr = t.getBoundingClientRect();
                      const ty = (tr.top + tr.bottom) / 2;
                      for (const sw of switches) {
                        const sr = sw.getBoundingClientRect();
                        const sy = (sr.top + sr.bottom) / 2;
                        let score = Math.abs(sy - ty);
                        // O switch fica à esquerda do texto; penaliza opções muito distantes.
                        if (sr.left > tr.left) score += 300;
                        if (!best || score < best.score) best = {sw, score};
                      }
                    }
                    if (best && best.sw && best.score < 260) return clickSwitch(best.sw);
                  }
                  // 2) Fallback: seção de declaração. A opção normal é a última.
                  const body = norm(document.body.innerText || '');
                  if (!body.includes('declaracao de tempestividade')) return false;
                  const sorted = switches.sort((a,b) => {
                    const ar=a.getBoundingClientRect(), br=b.getBoundingClientRect();
                    return Math.abs(ar.top-br.top) > 8 ? ar.top-br.top : ar.left-br.left;
                  });
                  return clickSwitch(sorted[sorted.length - 1]);
                }
            """)
            if ok:
                wait_small(self.page, 650)
                return True
        except Exception:
            pass
        if required:
            raise RuntimeError("Não consegui selecionar a declaração de tempestividade RRT NORMAL")
        return False
    # ------------------------------------------------------------------
    # Etapa pré-requisito / participação
    # ------------------------------------------------------------------
    def _selecionar_empresa_contratada_doc(self, required: bool = False) -> bool:
        """Seleciona a empresa configurada quando o campo existir no portal."""
        try:
            body = normalize_cmp(self.page.locator("body").inner_text(timeout=1200))
            if "empresa contratada" not in body:
                return False
        except Exception:
            return False
        option_text = DEFAULT_EMPRESA_CONTRATADA
        if select_by_label(self.page, ["Empresa Contratada"], option_text, required=False):
            logger.info("Empresa Contratada selecionada por label: %s", option_text)
            wait_small(self.page, 500)
            return True
        if select_first(
            self.page,
            [
                'select#inputEmpresaContratada',
                'select[name*="empresa" i]',
                'select[id*="empresa" i]',
                'select[formcontrolname*="empresa" i]',
                'select:visible',
            ],
            option_text,
            required=False,
        ):
            logger.info("Empresa Contratada selecionada por select: %s", option_text)
            wait_small(self.page, 500)
            return True
        try:
            selected = bool(self.page.evaluate(
                r"""
                terms => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const wanted = terms.map(norm).filter(Boolean);
                  const matchesDoc = text => wanted.every(t => norm(text).includes(t));
                  const allSelects = Array.from(document.querySelectorAll('select')).filter(visible);
                  const scored = allSelects.map(sel => {
                    const rect = sel.getBoundingClientRect();
                    const container = sel.closest('.form-group,.row,.card,.panel,section,fieldset,div') || sel.parentElement || sel;
                    const localText = norm(container.innerText || '');
                    const hasEmpresaLabel = localText.includes('empresa contratada');
                    const option = Array.from(sel.options || []).find(opt => matchesDoc(opt.textContent || opt.value || ''));
                    return {sel, option, score: (hasEmpresaLabel ? 0 : 1000) + rect.top};
                  }).filter(item => item.option).sort((a, b) => a.score - b.score);
                  if (!scored.length) return false;
                  const {sel, option} = scored[0];
                  sel.scrollIntoView({block:'center', inline:'center'});
                  sel.value = option.value;
                  option.selected = true;
                  sel.dispatchEvent(new Event('input', {bubbles:true}));
                  sel.dispatchEvent(new Event('change', {bubbles:true}));
                  sel.dispatchEvent(new Event('blur', {bubbles:true}));
                  return true;
                }
                """,
                DEFAULT_EMPRESA_CONTRATADA_TERMS,
            ))
            if selected:
                logger.info("Empresa Contratada selecionada por fallback DOM.")
                wait_small(self.page, 500)
                return True
        except Exception as exc:
            logger.info("Falha no fallback de Empresa Contratada: %s", exc)
        if required:
            debug = save_debug(self.page, "empresa_contratada_doc_nao_selecionada")
            raise RuntimeError(f"Nao consegui selecionar Empresa Contratada DOC. debug={debug}")
        logger.info("Campo Empresa Contratada detectado, mas a opcao DOC nao foi encontrada.")
        return False
    def etapa_pre_requisito_participacao(self, form: RRTForm) -> None:
        self._check_deadline("pré-requisito")
        self._session_watchdog()
        logger.info("Etapa pré-requisito/participação")
        wait_until_not_busy(self.page, 12000)
        wait_small(self.page, 700)
        step = self._current_step()
        if self._is_finalizar_contrato_page():
            logger.info("Portal já em Finalizar Contrato; pulando pré-requisito.")
            return
        if step == "contrato":
            logger.info("Portal já em Dados do Contrato; pulando pré-requisito.")
            return
        if step == "contratante":
            logger.info("Portal já em Dados do Contratante; pulando pré-requisito.")
            return
        if step != "pre_requisito":
            raise RuntimeError(
                "Não identifiquei a tela de pré-requisito/participação. "
                f"Etapa atual: {step}; controles={self._visible_controls_snapshot(40)}"
            )
        # A declaração inicial é obrigatória no RRT Mínimo. Ela precisa estar ON
        # antes do clique em Salvar e Avançar; versões anteriores clicavam antes
        # e ficavam presas nessa aba.
        if self._has_visible(['ui-switch[id^="declaracao-"]']):
            self._turn_on_switch('ui-switch[id^="declaracao-"]', index=0, required=True)
            wait_small(self.page, 400)
        # Processo de fiscalização: manter/selecionar "Não" quando o par de switches existir.
        self._turn_on_switch('ui-switch#inputProcessoFiscalizacaoNao, ui-switch[name="processoFiscalizacaoNao"]',
                             index=0, required=False)
        select_by_label(self.page, ["Forma de Participação", "Forma de Participacao"],
                        form.forma_participacao, required=False)
        select_first(self.page, ['select#inputParticipacaoTecnica', 'select[name="participacaoTecnica"]'],
                     form.forma_participacao, required=False)
        self._selecionar_empresa_contratada_doc(required=False)
        self._click_salvar_avancar(required=True)
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, STEP_WAIT_MS)
        new_step = self._wait_for_step(["contratante", "contrato"], timeout_ms=22000)
        if new_step not in {"contratante", "contrato"}:
            debug = save_debug(self.page, "pre_requisito_nao_avancou")
            raise RuntimeError(
                "Após Salvar e Avançar, a página não saiu da etapa de pré-requisito/participação. "
                f"Etapa detectada: {new_step}; debug={debug}; controles={self._visible_controls_snapshot(50)}"
            )
    # ------------------------------------------------------------------
    # Etapa contratante
    # ------------------------------------------------------------------
    def etapa_contratante(self, form: RRTForm) -> None:
        self._check_deadline("contratante")
        self._session_watchdog()
        logger.info("Etapa contratante")
        wait_small(self.page, STEP_WAIT_MS)
        cnpj = normalize_spaces(form.contratante_cnpj)
        flag_cadastrado = normalize_cmp(form.contratante_cadastrado_cau)
        usar_existente_obrigatorio = str_to_bool(form.contratante_cadastrado_cau)
        modo_legado_auto = not flag_cadastrado
        cnpj_busca = digits_only(cnpj) if (usar_existente_obrigatorio or modo_legado_auto) and digits_only(cnpj) else cnpj
        # Tenta campo "Nome/CPF/CNPJ" (placeholder)
        preenchido = False
        for attempt_fn in [
            lambda: self.page.get_by_placeholder("Nome/CPF/CNPJ").first,
            lambda: self.page.locator("input:visible").first,
        ]:
            try:
                campo = attempt_fn()
                campo.wait_for(state="visible", timeout=3000)
                campo.click()
                if usar_existente_obrigatorio or modo_legado_auto:
                    campo.fill("")
                    campo.type(cnpj_busca, delay=35)
                else:
                    campo.fill(cnpj_busca)
                preenchido = True
                break
            except Exception:
                pass
        if not preenchido:
            raise RuntimeError("Não consegui preencher o campo CNPJ/CPF do contratante.")
        wait_small(self.page, 2500 if (usar_existente_obrigatorio or modo_legado_auto) else 1500)
        if usar_existente_obrigatorio or modo_legado_auto:
            if (
                self._contratante_existente_carregado(cnpj, form.contratante_nome_razao)
                or self._selecionar_contratante_existente(cnpj, form.contratante_nome_razao)
            ):
                logger.info("Usando contratante ja cadastrado no SICCAU: %s", cnpj)
                self._avancar_contratante_existente(cnpj, form.contratante_nome_razao)
                return
            if usar_existente_obrigatorio:
                debug = save_debug(self.page, "contratante_cadastrado_nao_encontrado")
                raise RuntimeError(
                    "O formulario marcou 'cliente cadastrado no CAU = sim', mas o SICCAU nao encontrou/carregou "
                    f"o contratante pelo CPF/CNPJ informado ({cnpj}). Confira o documento ou marque 'nao' para cadastrar novo. "
                    f"debug={debug}; controles={self._visible_controls_snapshot(50)}"
                )
        logger.info("Seguindo cadastro novo do contratante: %s", cnpj)
        click_button_like(self.page, ["Novo Contratante"], required=False)
        wait_small(self.page, 800)
        self._confirmar_novo_contratante(required=False)
        deadline = time.monotonic() + 15
        while time.monotonic() < deadline:
            if first_visible(self.page, [
                'select#inputTipoDocumento',
                'input#inputDocumentoIdentificacao',
                'input#inputNomeContratante',
                'input[name^="documentoIdentificacao"]',
            ], timeout=800):
                break
            self._confirmar_novo_contratante(required=False)
            wait_small(self.page, 500)
        else:
            debug = save_debug(self.page, "formulario_novo_contratante_nao_abriu")
            raise RuntimeError(f"O formulario de novo contratante nao abriu; debug={debug}")
        # O HTML real do CAU usa ids específicos nesta etapa. As versões anteriores
        # tentavam preencher por label genérico e deixavam selects obrigatórios
        # sem valor (Tipo de Documento / Tipo / CEP), impedindo o avanço.
        select_first_force(
            self.page,
            ['select#inputTipoDocumento', 'select[name="tipoDocumento"]'],
            tipo_documento_por_numero(cnpj),
            required=False,
        )
        wait_small(self.page, 250)
        select_first_force(
            self.page,
            ['select#inputTipoContratante', 'select[name="tipoContratante"]'],
            form.tipo_contratante,
            required=False,
        )
        wait_small(self.page, 250)
        fill_first_force(
            self.page,
            ['input#inputDocumentoIdentificacao', 'input[name^="documentoIdentificacao"]'],
            cnpj,
            required=False,
        )
        fill_first_force(
            self.page,
            ['input#inputNomeContratante', 'input[name="nomeEstrangeiro"]'],
            form.contratante_nome_razao,
            required=False,
        )
        fill_first_force(self.page, ['input#inputEmail', 'input[name="email"]'], form.contratante_email, required=False)
        fill_first_force(self.page, ['input#inputTelefone', 'input[name="telefone"]'], form.contratante_tel, required=False)
        # País do contratante normalmente já vem como Brasil e pode estar desabilitado.
        select_first_force(self.page, ['select#inputPais0', 'select[name="pais0"]'], form.contratante_pais, required=False)
        fill_first_force(self.page, ['input#inputCep0', 'input[name="cep0"]'], format_cep_for_cau(form.contratante_cep), required=False)
        try:
            self.page.keyboard.press("Tab")
        except Exception:
            pass
        wait_until_not_busy(self.page, 6000)
        wait_small(self.page, 800)
        select_first_force(self.page, ['select#inputUf0', 'select[name="uf0"]'], form.contratante_uf, required=False)
        select_first_force(
            self.page,
            ['select#inputTipoLogradouro0', 'select[name="tipoLogradouro0"]'],
            form.contratante_tipo_logradouro,
            required=False,
        )
        fill_first_force(self.page, ['textarea#inputLogradouro0', 'textarea[name="logradouro0"]'], form.contratante_logradouro, required=False)
        fill_first_force(self.page, ['input#inputNumero0', 'input[name="numero0"]'], form.contratante_numero, required=False)
        fill_first_force(self.page, ['input#inputComplemento0', 'input[name="complemento0"]'], form.contratante_complemento, required=False)
        fill_first_force(self.page, ['input#inputBairro0', 'input[name="bairro0"]'], form.contratante_bairro, required=False)
        fill_first_force(self.page, ['input#inputCidade0', 'input[name="cidade0"]'], form.contratante_cidade, required=False)
        wait_small(self.page, 600)
        self._click_salvar_avancar(required=True)
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, STEP_WAIT_MS)
        new_step = self._wait_for_step(["contrato"], timeout_ms=22000)
        if new_step != "contrato":
            debug = save_debug(self.page, "contratante_nao_avancou")
            raise RuntimeError(
                "Após salvar o contratante, a página não chegou em Dados do Contrato. "
                f"Etapa detectada: {new_step}; debug={debug}; controles={self._visible_controls_snapshot(50)}"
            )
    # ------------------------------------------------------------------
    # Endereço da obra
    # ------------------------------------------------------------------
    def _fill_obra_endereco(self, form: RRTForm) -> None:
        self._session_watchdog()
        logger.info("Preenchendo endereço da obra/serviço")
        wait_until_not_busy(self.page, 8000)
        select_first(self.page, ['select#pais0', 'select[ng-reflect-name^="pais"]'],
                     form.obra_pais, required=False)
        fill_first(self.page, ['input#cep0', 'input[ng-reflect-name^="cep"]'],
                   format_cep_for_cau(form.obra_cep), required=False)
        try:
            self.page.keyboard.press("Tab")
        except Exception:
            pass
        # Aguarda API de CEP com timeout explícito (máx 8 s)
        try:
            self.page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            pass
        wait_until_not_busy(self.page, 6000)
        wait_small(self.page, 600)
        select_first(self.page, ['select#uf0', 'select[ng-reflect-name^="uf"]'],
                     form.obra_uf, required=False)
        select_first(self.page, ['select#tipoLogradouro0', 'select[ng-reflect-name^="tipoLogradouro"]'],
                     form.obra_tipo_logradouro, required=False)
        fill_first(self.page, ['textarea#logradouro0', 'textarea[ng-reflect-name^="logradouro"]', 'textarea'],
                   form.obra_logradouro, required=False)
        fill_first(self.page, ['input#numero0', 'input[ng-reflect-name^="numero"]'],
                   form.obra_numero, required=False)
        fill_first(self.page, ['input#complemento0', 'input[ng-reflect-name^="complemento"]'],
                   form.obra_complemento, required=False)
        fill_first(self.page, ['input#bairro0', 'input[ng-reflect-name^="bairro"]'],
                   form.obra_bairro, required=False)
        fill_first(self.page, ['input#cidade0', 'input[ng-reflect-name^="cidade"]'],
                   form.obra_cidade, required=False)
        fill_first(self.page, ['input#telefone0', 'input[ng-reflect-name^="telefone"]'],
                   form.obra_telefone, required=False)
    # ------------------------------------------------------------------
    # Vincular atividades
    # ------------------------------------------------------------------
    def _wait_select_enabled(self, selectors: List[str], min_opts: int = 2,
                              timeout_ms: int = 12000) -> Optional[Locator]:
        """Aguarda um select ficar habilitado com ao menos min_opts opções."""
        end = time.monotonic() + timeout_ms / 1000
        while time.monotonic() < end:
            self._check_deadline("aguarda select")
            loc = first_visible(self.page, selectors, timeout=1000)
            if loc:
                try:
                    disabled = bool(loc.evaluate(
                        "el => el.disabled || el.getAttribute('ng-reflect-is-disabled')==='true'"
                    ))
                    if not disabled and loc.locator("option").count() >= min_opts:
                        return loc
                except Exception:
                    return loc
            try:
                self.page.wait_for_timeout(300)
            except Exception:
                return None
        return None
    def _prepare_activity_group(
        self,
        group_selectors: List[str],
        activity_selectors: List[str],
        group_label: str,
        timeout_ms: int = 10000,
    ) -> bool:
        """Prepara o grupo mesmo quando o SICCAU trava o select apos a primeira atividade."""
        target = normalize_cmp(group_label)
        prefix = "1." if "projeto" in target else "2." if "execu" in target else ""
        end = time.monotonic() + timeout_ms / 1000
        while time.monotonic() < end:
            self._check_deadline("prepara grupo atividade")
            grp = first_visible(self.page, group_selectors, timeout=700)
            if grp:
                try:
                    disabled = bool(grp.evaluate(
                        "el => el.disabled || el.getAttribute('ng-reflect-is-disabled')==='true'"
                    ))
                    if not disabled:
                        select_first(self.page, group_selectors, group_label, required=True)
                        wait_until_not_busy(self.page, 8000)
                        wait_small(self.page, 600)
                        return True
                except Exception:
                    pass
            try:
                state = self.page.evaluate(r"""
                    ({groupSelectors, activitySelectors, target, prefix}) => {
                      const norm = s => String(s || '')
                        .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                        .replace(/\s+/g, ' ').trim().toLowerCase();
                      const visible = el => {
                        if (!el) return false;
                        const st = window.getComputedStyle(el);
                        const r = el.getBoundingClientRect();
                        return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                      };
                      const firstVisible = selectors => {
                        for (const sel of selectors) {
                          for (const el of Array.from(document.querySelectorAll(sel))) {
                            if (visible(el)) return el;
                          }
                        }
                        return null;
                      };
                      const selectedText = sel => {
                        if (!sel) return '';
                        const opt = sel.options && sel.selectedIndex >= 0 ? sel.options[sel.selectedIndex] : null;
                        return norm([opt && opt.text, sel.value, sel.getAttribute('ng-reflect-model')].filter(Boolean).join(' '));
                      };
                      const group = firstVisible(groupSelectors);
                      const activity = firstVisible(activitySelectors);
                      const groupDisabled = Boolean(group && (group.disabled || group.getAttribute('ng-reflect-is-disabled') === 'true'));
                      const groupText = selectedText(group);
                      const groupOk =
                        Boolean(groupText && target && groupText.includes(target)) ||
                        (target.includes('projeto') && groupText.includes('projeto')) ||
                        (target.includes('execu') && groupText.includes('execu'));
                      const activityEnabled = Boolean(activity && !(activity.disabled || activity.getAttribute('ng-reflect-is-disabled') === 'true'));
                      const optionTexts = activity ? Array.from(activity.options || []).map(o => norm(o.text || o.value || '')) : [];
                      const activityGroupOk = Boolean(activityEnabled && prefix && optionTexts.some(t => t.startsWith(prefix)));
                      return {groupDisabled, groupText, groupOk, activityEnabled, activityGroupOk};
                    }
                """, {
                    "groupSelectors": group_selectors,
                    "activitySelectors": activity_selectors,
                    "target": target,
                    "prefix": prefix,
                })
                if state and state.get("groupDisabled") and (state.get("groupOk") or state.get("activityGroupOk")):
                    logger.info(
                        "Grupo de atividade travado pelo SICCAU no grupo correto (%s); seguindo pelo select de atividade.",
                        state.get("groupText") or group_label,
                    )
                    return True
            except Exception:
                pass
            wait_small(self.page, 350)
        return False
    def _vincular_atividades(self, group_label: str, activities: List[ActivityChoice]) -> None:
        """
        Seleciona Grupo → Atividade → Quantidade → Unidade → clica "Vincular Atividade".
        Re-tenta uma vez em caso de falha.
        """
        GROUP_SEL = ['select#grupo_atividades0',
                     'select[ng-reflect-name^="grupo_atividades"]',
                     'select[id*="grupo" i]']
        ACT_SEL   = ['select#atuacaoAtividadeServico0',
                     'select[ng-reflect-name^="atuacaoAtividadeServico"]',
                     'select[id*="Atividade"]',
                     'select[id*="atividade" i]']
        QTY_SEL   = ['input#quantidade0', 'input[ng-reflect-name^="quantidade"]']
        UNI_SEL   = ['select#unidade_medida0', 'select[ng-reflect-name^="unidade_medida"]']
        for act in activities:
            self._check_deadline(f"vincular {act.code}")
            self._session_watchdog()
            logger.info("Vinculando atividade %s (%s %s)", act.code, act.quantity, act.unit)
            for attempt in range(2):
                try:
                    # 1. Seleciona grupo
                    grp = self._prepare_activity_group(GROUP_SEL, ACT_SEL, group_label, timeout_ms=10000)
                    if not grp:
                        raise RuntimeError("Select de grupo não ficou disponível.")
                    # Grupo ja preparado acima; pode estar travado pelo SICCAU no grupo correto.
                    wait_until_not_busy(self.page, 8000)
                    wait_small(self.page, 600)
                    # 2. Seleciona atividade pelo código
                    act_loc = self._wait_select_enabled(ACT_SEL, min_opts=2, timeout_ms=12000)
                    if not act_loc:
                        raise RuntimeError(f"Select de atividade não ficou disponível para {act.code}.")
                    # Procura option cujo texto ou value contém o código
                    opts = act_loc.locator("option")
                    found_val: Optional[str] = None
                    found_lbl: Optional[str] = None
                    for i in range(opts.count()):
                        o = opts.nth(i)
                        t = normalize_spaces(o.inner_text())
                        v = o.get_attribute("value") or ""
                        if act.code in t or act.code in v:
                            found_val = v
                            found_lbl = t
                            break
                    if found_val is None:
                        raise RuntimeError(f"Código {act.code} não encontrado no select de atividades.")
                    try:
                        act_loc.select_option(value=found_val, timeout=ACTION_TIMEOUT_MS)
                    except Exception:
                        act_loc.select_option(label=found_lbl, timeout=ACTION_TIMEOUT_MS)
                    wait_until_not_busy(self.page, 8000)
                    wait_small(self.page, 500)
                    # 3. Quantidade
                    qty_loc = first_visible(self.page, QTY_SEL, timeout=5000)
                    if qty_loc:
                        try:
                            qty_loc.fill(str(act.quantity), timeout=ACTION_TIMEOUT_MS)
                        except Exception:
                            qty_loc.evaluate(
                                "(el,v)=>{el.value=v;el.dispatchEvent(new Event('input',{bubbles:true}));el.dispatchEvent(new Event('change',{bubbles:true}));}",
                                str(act.quantity),
                            )
                    else:
                        fill_by_label(self.page, ["Quantidade"], act.quantity, required=False)
                    # 4. Unidade de medida
                    uni_loc = self._wait_select_enabled(UNI_SEL, min_opts=2, timeout_ms=8000)
                    if uni_loc:
                        select_first(self.page, UNI_SEL, act.unit, required=False)
                    else:
                        select_by_label(self.page, ["Unidade de Medida"], act.unit, required=False)
                    # 5. Clica "Vincular Atividade" — usa get_by_role como primária + force=True
                    vinculou = False
                    for fn in [
                        lambda: self.page.get_by_role("button", name="Vincular Atividade").first.click(
                            timeout=ACTION_TIMEOUT_MS, force=True
                        ),
                        lambda: self.page.locator('button[title="Vincular Atividade"]').first.click(
                            timeout=ACTION_TIMEOUT_MS, force=True
                        ),
                        lambda: self.page.locator('button.btn-success:has-text("Vincular")').first.click(
                            timeout=ACTION_TIMEOUT_MS, force=True
                        ),
                        lambda: click_button_like(self.page, ["Vincular Atividade", "Vincular"], required=True),
                    ]:
                        try:
                            fn()
                            vinculou = True
                            break
                        except Exception:
                            pass
                    if not vinculou:
                        raise RuntimeError("Não consegui clicar em 'Vincular Atividade'.")
                    wait_until_not_busy(self.page, 12000)
                    wait_small(self.page, 800)
                    break  # sucesso — sai do loop de tentativas
                except Exception as e:
                    if attempt == 0:
                        logger.warning("Tentativa 1 falhou para %s: %s — retentando.", act.code, e)
                        self._session_watchdog()
                        wait_small(self.page, 1000)
                    else:
                        raise
    def _activity_option_texts(self) -> List[str]:
        act_selectors = [
            'select#atuacaoAtividadeServico0',
            'select[ng-reflect-name^="atuacaoAtividadeServico"]',
            'select[id*="Atividade"]',
            'select[id*="atividade" i]',
        ]
        loc = self._wait_select_enabled(act_selectors, min_opts=2, timeout_ms=12000)
        if not loc:
            return []
        texts: List[str] = []
        try:
            opts = loc.locator("option")
            for i in range(opts.count()):
                text = normalize_spaces(opts.nth(i).inner_text())
                if text:
                    texts.append(text)
        except Exception:
            pass
        return texts
    def _activity_option_texts_for_group(self, group_label: str) -> List[str]:
        group_selectors = [
            'select#grupo_atividades0',
            'select[ng-reflect-name^="grupo_atividades"]',
            'select[id*="grupo" i]',
        ]
        try:
            grp = self._wait_select_enabled(group_selectors, min_opts=1, timeout_ms=8000)
            if grp:
                select_first(self.page, group_selectors, group_label, required=False)
                wait_until_not_busy(self.page, 8000)
                wait_small(self.page, 800)
        except Exception:
            pass
        return self._activity_option_texts()
    def capturar_catalogo_atividades(self) -> Dict[str, object]:
        """Extrai as opções de Projeto/Execução da tela de atividades atual."""
        if not self._is_contrato_obra_atividades_page():
            self.open_cadastro("simples")
        if not self._is_contrato_obra_atividades_page():
            debug = save_debug(self.page, "catalogo_atividades_tela_nao_encontrada")
            raise RuntimeError(f"Não consegui chegar à tela de atividades para atualizar o catálogo. debug={debug}")
        project_options = self._activity_option_texts_for_group("Projeto")
        execution_options = self._activity_option_texts_for_group("Execução")
        # Quando o grupo fica travado pelo portal, aproveita a lista atual como
        # fallback do grupo correspondente ao prefixo dos códigos visíveis.
        current = self._activity_option_texts()
        if not project_options and any(text.startswith("1.") for text in current):
            project_options = current
        if not execution_options and any(text.startswith("2.") for text in current):
            execution_options = current
        catalog = catalog_from_option_texts(project_options, execution_options, source="portal_siccau")
        if not catalog.get("project") and not catalog.get("execution"):
            debug = save_debug(self.page, "catalogo_atividades_vazio")
            raise RuntimeError(f"O portal abriu, mas não encontrei atividades de Projeto/Execução. debug={debug}")
        return catalog
    # ------------------------------------------------------------------
    # Retificacao segura
    # ------------------------------------------------------------------
    def _retification_controls(self) -> List[Dict[str, object]]:
        try:
            rows = self.page.evaluate(r"""
                () => {
                  const visible = el => {
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const esc = s => String(s || '').replace(/\\/g, '\\\\').replace(/"/g, '\\"');
                  const selector = el => {
                    if (el.id) return '#' + CSS.escape(el.id);
                    const name = el.getAttribute('name') || el.getAttribute('ng-reflect-name');
                    if (name) return (el.tagName || '').toLowerCase() + '[name="' + esc(name) + '"]';
                    return '';
                  };
                  const label = el => {
                    if (el.id) {
                      const direct = document.querySelector('label[for="' + CSS.escape(el.id) + '"]');
                      if (direct) return direct.innerText || direct.textContent || '';
                    }
                    const parent = el.closest('label,.form-group,.row,div');
                    return parent ? (parent.innerText || parent.textContent || '').slice(0, 240) : '';
                  };
                  return Array.from(document.querySelectorAll('input,textarea,select,[contenteditable="true"]'))
                    .filter(visible)
                    .map(el => ({
                      tag: (el.tagName || '').toLowerCase(),
                      type: el.getAttribute('type') || '',
                      id: el.id || '',
                      name: el.getAttribute('name') || el.getAttribute('ng-reflect-name') || '',
                      label: label(el).replace(/\s+/g, ' ').trim(),
                      selector: selector(el),
                      value: el.value || el.innerText || el.textContent || ''
                    }))
                    .filter(row => row.selector);
                }
            """)
            return rows if isinstance(rows, list) else []
        except Exception:
            return []
    @staticmethod
    def _map_retification_controls(controls: List[Dict[str, object]]) -> Dict[str, Dict[str, object]]:
        aliases = {
            "valor_contrato": ["valor contrato", "valor do contrato"],
            "valor_honorarios": ["honorario", "honorário"],
            "contratante": ["contratante", "nome/razao", "nome/razão"],
            "obra_cep": ["cep"],
            "obra_tipo_logradouro": ["tipo logradouro", "tipo de logradouro"],
            "obra_logradouro": ["logradouro", "endereco", "endereço"],
            "obra_numero": ["numero", "número"],
            "obra_complemento": ["complemento"],
            "obra_bairro": ["bairro"],
            "obra_cidade": ["cidade", "municipio", "município"],
            "previsao_termino": ["previsao", "previsão"],
            "descricao_objeto": ["descricao", "descrição", "objeto"],
            "empresa_contratada_incluir": ["empresa contratada"],
            "justificativa": ["justificativa", "motivo"],
        }
        mapped: Dict[str, Dict[str, object]] = {}
        for key, wanted in aliases.items():
            for control in controls:
                haystack = normalize_cmp(" ".join(str(control.get(part, "")) for part in ("id", "name", "label")))
                if any(normalize_cmp(alias) in haystack for alias in wanted):
                    mapped[key] = control
                    break
        return mapped
    def _click_visible_exact(self, texts: List[str], *, required: bool = True) -> bool:
        """Click a visible control whose text matches exactly."""
        for text in texts:
            pattern = re.compile(rf"^\s*{re.escape(text)}\s*$", re.I)
            for role in ("link", "button"):
                try:
                    loc = self.page.get_by_role(role, name=pattern).first
                    loc.wait_for(state="visible", timeout=2500)
                    loc.scroll_into_view_if_needed(timeout=2500)
                    try:
                        loc.click(timeout=2500)
                    except Exception:
                        loc.click(timeout=2500, force=True)
                    return True
                except Exception:
                    pass
            try:
                loc = self.page.get_by_text(pattern, exact=True).first
                loc.wait_for(state="visible", timeout=2500)
                loc.scroll_into_view_if_needed(timeout=2500)
                try:
                    loc.click(timeout=2500)
                except Exception:
                    loc.click(timeout=2500, force=True)
                return True
            except Exception:
                pass
        if required:
            raise RuntimeError(f"Controle nao encontrado: {texts}")
        return False
    def _body_text(self) -> str:
        try:
            return normalize_spaces(self.page.locator("body").inner_text(timeout=3500))
        except Exception:
            return ""
    def _wait_body_contains(self, texts: List[str], timeout_ms: int = 15000) -> str:
        deadline = time.monotonic() + timeout_ms / 1000
        wanted = [normalize_cmp(text) for text in texts]
        body = ""
        while time.monotonic() < deadline:
            body = self._body_text()
            normalized = normalize_cmp(body)
            if any(text in normalized for text in wanted):
                return body
            wait_small(self.page, 350)
        return body
    def _click_visible_contains(self, texts: List[str], *, required: bool = True) -> bool:
        """Click a visible button/link/control whose text contains one of the targets."""
        targets = [normalize_cmp(text) for text in texts if str(text or "").strip()]
        if not targets:
            return False
        for target in texts:
            pattern = re.compile(re.escape(target), re.I)
            for role in ("button", "link"):
                try:
                    loc = self.page.get_by_role(role, name=pattern).first
                    loc.wait_for(state="visible", timeout=2500)
                    loc.scroll_into_view_if_needed(timeout=2500)
                    try:
                        loc.click(timeout=2500)
                    except Exception:
                        loc.click(timeout=2500, force=True)
                    return True
                except Exception:
                    pass
        try:
            clicked = bool(self.page.evaluate(r"""
                targets => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const main = document.querySelector('router-outlet')?.parentElement || document.querySelector('main') || document.body;
                  const els = Array.from(main.querySelectorAll('button,a,input,[role="button"],[title],[aria-label]')).filter(visible);
                  for (const el of els) {
                    const txt = norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '');
                    if (!targets.some(t => txt.includes(t))) continue;
                    el.scrollIntoView({block:'center', inline:'center'});
                    ['mouseover','mousedown','mouseup','click'].forEach(type =>
                      el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                    );
                    return true;
                  }
                  return false;
                }
            """, targets))
            if clicked:
                return True
        except Exception:
            pass
        if required:
            raise RuntimeError(f"Controle nao encontrado: {texts}")
        return False
    def _click_retificar_rrt_from_detail(self) -> bool:
        """Starts the retification wizard from the detail page, without submitting anything."""
        for selector in [
            'button[title*="Retificar RRT" i]',
            'a[title*="Retificar RRT" i]',
            'button:has-text("Retificar RRT")',
            'a:has-text("Retificar RRT")',
            '[role="button"]:has-text("Retificar RRT")',
        ]:
            try:
                loc = self.page.locator(selector).first
                loc.wait_for(state="visible", timeout=2500)
                loc.scroll_into_view_if_needed(timeout=2500)
                try:
                    loc.click(timeout=2500)
                except Exception:
                    loc.click(timeout=2500, force=True)
                return True
            except Exception:
                pass
        return self._click_visible_contains(["Retificar RRT"], required=False)
    def _click_alterar_contrato_if_present(self) -> bool:
        """Open the contract editor action when the retification wizard exposes it."""
        if self._click_visible_contains(["Alterar Contrato"], required=False):
            wait_until_not_busy(self.page, 12000)
            wait_small(self.page, 800)
            return True
        if not self._click_visible_contains(["Acoes", "Ações"], required=False):
            return False
        wait_small(self.page, 400)
        if self._click_visible_contains(["Alterar Contrato"], required=False):
            wait_until_not_busy(self.page, 12000)
            wait_small(self.page, 800)
            return True
        return False
    def _click_retification_salvar_avancar(self) -> bool:
        """Click only the retification wizard's Save/Next button, never cancel/finalize."""
        try:
            clicked = bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const main = document.querySelector('router-outlet')?.parentElement || document.querySelector('main') || document.body;
                  const candidates = Array.from(main.querySelectorAll('button,a,input,[role="button"],[title]'))
                    .filter(visible)
                    .map(el => ({
                      el,
                      txt: norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || ''),
                      r: el.getBoundingClientRect()
                    }))
                    .filter(x =>
                      (x.txt.includes('salvar e avancar') || x.txt === 'avancar') &&
                      !x.txt.includes('cancelar') &&
                      !x.txt.includes('finalizar') &&
                      !x.txt.includes('concluir') &&
                      !x.txt.includes('enviar')
                    );
                  if (!candidates.length) return false;
                  candidates.sort((a, b) => (b.r.top - a.r.top) || (b.r.left - a.r.left));
                  const el = candidates[0].el;
                  el.scrollIntoView({block:'center', inline:'center'});
                  ['mouseover','mousedown','mouseup','click'].forEach(type =>
                    el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                  );
                  return true;
                }
            """))
            if clicked:
                return True
        except Exception:
            pass
        return self._click_visible_contains(["Salvar e Avançar", "Salvar e Avancar", "Avançar", "Avancar"], required=False)
    def _has_retification_final_controls(self) -> bool:
        try:
            body = normalize_cmp(self._body_text())
        except Exception:
            body = ""
        danger_terms = [
            "finalizar retificacao",
            "concluir retificacao",
            "enviar retificacao",
            "confirmar retificacao",
            "concluir cadastro rrt",
        ]
        if any(term in body for term in danger_terms):
            return True
        try:
            return bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const danger = ['finalizar retificacao','concluir retificacao','enviar retificacao','confirmar retificacao','concluir cadastro rrt'];
                  return Array.from(document.querySelectorAll('button,a,[role="button"],input,[title]'))
                    .filter(visible)
                    .some(el => {
                      const txt = norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '');
                      return danger.some(term => txt.includes(term));
                    });
                }
            """))
        except Exception:
            return False
    def _click_retification_visualizar_atividades(self) -> bool:
        """Click the safe final-screen icon that only opens activities/description."""
        try:
            clicked = bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const danger = ['concluir', 'finalizar', 'enviar', 'cancelar', 'alterar', 'excluir', 'acessibilidade'];
                  const controls = Array.from(document.querySelectorAll('button,a,[role="button"],[title]'))
                    .filter(visible)
                    .map(el => {
                      const titles = Array.from(el.querySelectorAll('[title]')).map(child => child.title || '').join(' ');
                      const classes = [
                        el.className || '',
                        ...Array.from(el.querySelectorAll('*')).map(child => child.className || '')
                      ].join(' ');
                      const raw = [
                        el.innerText || el.textContent || '',
                        el.value || '',
                        el.title || '',
                        el.getAttribute('aria-label') || '',
                        titles,
                        classes
                      ].join(' ');
                      const text = norm(raw);
                      return {el, text, classes: String(classes || ''), rect: el.getBoundingClientRect()};
                    })
                    .filter(item => {
                      const hasSafeTitle =
                        item.text.includes('visualizar atividades contratadas') ||
                        item.text.includes('visualizar atividades') ||
                        item.text.includes('tipologia/descricao') ||
                        item.text.includes('tipologia descricao') ||
                        /\bfa-list-alt\b/.test(item.classes);
                      return hasSafeTitle && !danger.some(term => item.text.includes(term));
                    });
                  if (!controls.length) return false;
                  controls.sort((a, b) => {
                    const aIcon = /\bfa-list-alt\b/.test(a.classes) ? 1 : 0;
                    const bIcon = /\bfa-list-alt\b/.test(b.classes) ? 1 : 0;
                    return (bIcon - aIcon) || (b.rect.top - a.rect.top) || (b.rect.left - a.rect.left);
                  });
                  const el = controls[0].el;
                  el.scrollIntoView({block:'center', inline:'center'});
                  ['mouseover','mousedown','mouseup','click'].forEach(type =>
                    el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                  );
                  return true;
                }
            """))
            if clicked:
                wait_until_not_busy(self.page, 10000)
                wait_small(self.page, 900)
                return True
        except Exception:
            pass
        return False
    def _visible_modal_text(self) -> str:
        try:
            text = self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '').replace(/\s+\n/g, '\n').replace(/[ \t]+/g, ' ').trim();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const selectors = [
                    'ngb-modal-window',
                    '.modal.show',
                    '.modal-dialog',
                    '.modal-content',
                    '[role="dialog"]',
                    '.cdk-overlay-pane',
                    '.swal2-popup',
                    '.popover'
                  ];
                  const panels = selectors
                    .flatMap(selector => Array.from(document.querySelectorAll(selector)))
                    .filter(visible)
                    .map(el => ({
                      text: norm(el.innerText || el.textContent || ''),
                      rect: el.getBoundingClientRect()
                    }))
                    .filter(item => item.text);
                  if (!panels.length) return '';
                  panels.sort((a, b) => (b.text.length - a.text.length) || ((b.rect.width * b.rect.height) - (a.rect.width * a.rect.height)));
                  return panels[0].text;
                }
            """)
            return normalize_spaces(str(text or ""))
        except Exception:
            return ""
    def _close_retification_visual_modal(self) -> None:
        try:
            closed = bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const modals = Array.from(document.querySelectorAll('ngb-modal-window,.modal.show,.modal-dialog,.modal-content,[role="dialog"],.cdk-overlay-pane,.swal2-popup'))
                    .filter(visible);
                  if (!modals.length) return false;
                  const modal = modals[0];
                  const controls = Array.from(modal.querySelectorAll('button,a,[role="button"],[aria-label],[title]'))
                    .filter(visible)
                    .map(el => ({
                      el,
                      text: norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '')
                    }))
                    .filter(item =>
                      item.text === 'x' ||
                      item.text === '×' ||
                      item.text.includes('fechar') ||
                      item.text.includes('ok') ||
                      item.text.includes('voltar')
                    );
                  if (!controls.length) return false;
                  const el = controls[0].el;
                  el.scrollIntoView({block:'center', inline:'center'});
                  ['mouseover','mousedown','mouseup','click'].forEach(type =>
                    el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                  );
                  return true;
                }
            """))
            if closed:
                wait_small(self.page, 500)
                return
        except Exception:
            pass
        try:
            self.page.keyboard.press("Escape")
            wait_small(self.page, 500)
        except Exception:
            pass
    @staticmethod
    def _parse_description_from_retification_text(text: str) -> str:
        text = normalize_spaces(text)
        if not text:
            return ""
        patterns = [
            r"descri[cç][aã]o\s+do\s+servi[cç]o\s*:?\s*(.+?)(?=\s+(?:atividades?|tipologia|acessibilidade|endere[cç]o|$))",
            r"descri[cç][aã]o\s+do\s+objeto\s*:?\s*(.+?)(?=\s+(?:atividades?|tipologia|acessibilidade|endere[cç]o|$))",
            r"objeto\s*:?\s*(.+?)(?=\s+(?:atividades?|tipologia|acessibilidade|endere[cç]o|$))",
        ]
        for pattern in patterns:
            match = re.search(pattern, text, re.I)
            if match:
                value = normalize_spaces(match.group(1))
                if value and len(value) > 5:
                    return value[:4000]
        return ""
    @staticmethod
    def _parse_activities_from_retification_text(text: str) -> List[Dict[str, str]]:
        text = normalize_spaces(text)
        if not text:
            return []
        code_re = re.compile(r"\b[12]\.\d+(?:\.\d+)*\b")
        unit_re = re.compile(r"\b(\d+(?:[.,]\d+)?)\s*(m(?:\u00b2|2)|metros?\s+quadrados?|un|und|unidade|km|ha|kva)\b", re.I)
        matches = list(code_re.finditer(text))
        chunks = [
            text[match.start():(matches[index + 1].start() if index + 1 < len(matches) else len(text))]
            for index, match in enumerate(matches)
        ]
        activities: List[Dict[str, str]] = []
        for chunk in chunks:
            chunk = normalize_spaces(chunk)
            if not code_re.search(chunk):
                continue
            for code in code_re.findall(chunk):
                group = "projeto" if code.startswith("1.") else "execucao" if code.startswith("2.") else ""
                if not group:
                    continue
                quantity = ""
                unit = ""
                match = unit_re.search(chunk)
                if match:
                    quantity = match.group(1)
                    unit = match.group(2)
                    if normalize_cmp(unit) in {"m2", "metro quadrado", "metros quadrados"}:
                        unit = "m²"
                    elif normalize_cmp(unit) in {"und", "unidade"}:
                        unit = "UN"
                    elif normalize_cmp(unit) == "kva":
                        unit = "kVA"
                label = re.sub(r"\b\d+(?:[.,]\d+)?\s*(?:m(?:\u00b2|2)|metros?\s+quadrados?|un|und|unidade|km|ha|kva)\b", "", chunk, flags=re.I)
                label = normalize_spaces(label)
                candidate = {
                    "grupo": group,
                    "codigo": code,
                    "label": label[:220],
                    "quantidade": quantity,
                    "unidade": unit,
                }
                activities.append(candidate)
        return activities
    def _capture_final_contract_visualization(self) -> Dict[str, object]:
        if not self._click_retification_visualizar_atividades():
            return {}
        modal_text = ""
        deadline = time.monotonic() + 8
        while time.monotonic() < deadline:
            modal_text = self._visible_modal_text()
            if modal_text and (
                "atividade" in normalize_cmp(modal_text)
                or "descricao" in normalize_cmp(modal_text)
                or re.search(r"\b[12]\.\d+(?:\.\d+)*\b", modal_text)
            ):
                break
            wait_small(self.page, 400)
        debug_path = save_debug(self.page, "retificacao_visualizacao_atividades")
        description = self._parse_description_from_retification_text(modal_text)
        activities = self._parse_activities_from_retification_text(modal_text)
        if not activities:
            activities = self._capture_retification_activities()
        self._close_retification_visual_modal()
        if not modal_text and not activities and not description:
            return {}
        return {
            "fields": {"descricao_servico": description},
            "atividades": activities,
            "raw_visual_text": modal_text[:8000],
            "debug_path": debug_path,
        }
    def _read_retification_description(self) -> str:
        try:
            value = self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '').replace(/\s+\n/g, '\n').replace(/[ \t]+/g, ' ').trim();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const candidates = [
                    'div.ck-editor__editable[contenteditable="true"]',
                    '[contenteditable="true"]',
                    'textarea[id*="descricao" i]',
                    'textarea[name*="descricao" i]',
                    'textarea[id*="objeto" i]',
                    'textarea[name*="objeto" i]'
                  ];
                  for (const selector of candidates) {
                    for (const el of Array.from(document.querySelectorAll(selector)).filter(visible)) {
                      const text = norm(el.value || el.innerText || el.textContent || '');
                      if (text) return text;
                    }
                  }
                  const labels = Array.from(document.querySelectorAll('label,.form-group,div')).filter(visible);
                  for (const el of labels) {
                    const txt = norm(el.innerText || el.textContent || '');
                    const low = txt.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
                    if ((low.includes('descricao do servico') || low.includes('descricao do objeto')) && txt.length > 30) {
                      return txt.replace(/^.*?(Descricao|Descrição).*?:?/i, '').trim();
                    }
                  }
                  return '';
                }
            """)
            return normalize_spaces(str(value or ""))
        except Exception:
            return ""
    def _capture_retification_activities(self) -> List[Dict[str, str]]:
        try:
            rows = self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '').replace(/\s+/g, ' ').trim();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const codeRe = /\b[12]\.\d+(?:\.\d+)*\b/g;
                  const out = [];
                  const push = (text, source) => {
                    text = norm(text);
                    const low = text.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
                    if (!text || (!codeRe.test(text) && !low.includes('atividade:'))) return;
                    codeRe.lastIndex = 0;
                    out.push({text, source});
                  };
                  const activityCards = Array.from(document.querySelectorAll('.alert.bg-white.border.shadow.mt-1'))
                    .filter(visible)
                    .filter(el => {
                      const low = norm(el.innerText || el.textContent || '')
                        .normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
                      return low.includes('grupo:') && low.includes('atividade:');
                    });
                  for (const card of activityCards) {
                    push(card.innerText || card.textContent || '', 'activity-card');
                  }
                  if (out.length) return out;
                  for (const el of Array.from(document.querySelectorAll('tr,li,.row,.card,.form-group,fieldset,div')).filter(visible)) {
                    const text = norm(el.innerText || el.textContent || '');
                    if (text.length >= 8 && text.length <= 900) push(text, 'text');
                  }
                  for (const sel of Array.from(document.querySelectorAll('select')).filter(visible)) {
                    const opt = sel.options && sel.selectedIndex >= 0 ? sel.options[sel.selectedIndex] : null;
                    const selected = norm(opt ? opt.textContent : '');
                    if (!codeRe.test(selected)) continue;
                    codeRe.lastIndex = 0;
                    const box = sel.closest('.row,.form-group,fieldset,div') || sel.parentElement;
                    const values = [];
                    if (box) {
                      for (const input of Array.from(box.querySelectorAll('input,textarea')).filter(visible)) {
                        const v = norm(input.value || input.innerText || input.textContent || '');
                        if (v) values.push(v);
                      }
                    }
                    push([selected, ...values].join(' '), 'selected');
                  }
                  return out;
                }
            """)
        except Exception:
            rows = []
        if not isinstance(rows, list):
            rows = []
        unit_re = re.compile(r"\b(\d+(?:[.,]\d+)?)\s*(m(?:\u00b2|2)|metros?\s+quadrados?|un|und|unidade|km|ha)\b", re.I)
        catalog_entries: List[Dict[str, str]] = []
        catalog_by_code: Dict[str, Dict[str, str]] = {}
        catalog = load_activity_catalog(BASE_DIR)
        for section, group in (("project", "projeto"), ("execution", "execucao")):
            for item in catalog.get(section, []):
                if not isinstance(item, dict):
                    continue
                code = normalize_spaces(str(item.get("code", "")))
                label = normalize_spaces(str(item.get("label", "")))
                if not code or not label:
                    continue
                entry = {
                    "grupo": group,
                    "codigo": code,
                    "label": label,
                    "label_cmp": normalize_cmp(label),
                }
                catalog_entries.append(entry)
                catalog_by_code[code] = entry
        activities: List[Dict[str, str]] = []
        fallback_activities: Dict[str, Dict[str, str]] = {}
        for raw in rows:
            if not isinstance(raw, dict):
                continue
            text = normalize_spaces(str(raw.get("text", "")))
            text_cmp = normalize_cmp(text)
            codes = re.findall(r"\b[12]\.\d+(?:\.\d+)*\b", text)
            matched_entries = [catalog_by_code[code] for code in codes if code in catalog_by_code]
            if not matched_entries:
                matched_entries = [
                    entry for entry in catalog_entries
                    if entry["label_cmp"] and entry["label_cmp"] in text_cmp
                ]
            for entry in matched_entries:
                code = entry["codigo"]
                group = entry["grupo"]
                if not group:
                    continue
                quantity = ""
                unit = ""
                match = unit_re.search(text)
                if match:
                    quantity = match.group(1)
                    unit = match.group(2)
                    if normalize_cmp(unit) in {"m2", "metro quadrado", "metros quadrados"}:
                        unit = "m²"
                    elif normalize_cmp(unit) in {"und", "unidade"}:
                        unit = "UN"
                label = entry["label"] or re.sub(
                    r"\b\d+(?:[.,]\d+)?\s*(?:m(?:\u00b2|2)|metros?\s+quadrados?|un|und|unidade|km|ha)\b",
                    "",
                    text,
                    flags=re.I,
                )
                label = normalize_spaces(label)
                key = f"{group}:{code}"
                candidate = {
                    "grupo": group,
                    "codigo": code,
                    "label": label[:220],
                    "quantidade": quantity,
                    "unidade": unit,
                }
                if str(raw.get("source", "")) == "activity-card":
                    activities.append(candidate)
                    continue
                current = fallback_activities.get(key)
                if not current or (not current.get("quantidade") and quantity) or len(label) < len(current.get("label", "")):
                    fallback_activities[key] = candidate
        return activities or list(fallback_activities.values())
    def _cancel_retification_draft(self) -> str:
        """Best-effort cancellation after read-only inspection."""
        try:
            if not self._click_visible_contains(["Cancelar Retificacao RRT", "Cancelar Retificação RRT", "Cancelar"], required=False):
                return "cancel_button_not_found_browser_closed"
            wait_small(self.page, 600)
            self._click_visible_contains(["Sim", "Confirmar", "OK"], required=False)
            wait_until_not_busy(self.page, 10000)
            wait_small(self.page, 800)
            return "cancel_requested"
        except Exception as exc:
            return f"cancel_failed: {exc}"
    def _advance_retification_to_readable_editor(self, parar_em: str) -> str:
        """Navigate inside the retification wizard only until data can be read."""
        last_stage = "editor"
        self._retification_visual_snapshot = {}
        for _ in range(7):
            self._session_watchdog()
            wait_until_not_busy(self.page, 10000)
            wait_small(self.page, 700)
            if self._has_retification_final_controls():
                if self._click_alterar_contrato_if_present():
                    last_stage = "contrato"
                    continue
                visual_snapshot = self._capture_final_contract_visualization()
                if visual_snapshot:
                    self._retification_visual_snapshot = visual_snapshot
                    return "visualizacao_final"
                raise RuntimeError("Inspecao interrompida antes de qualquer controle final de envio da retificacao.")
            if self._is_contrato_obra_atividades_page():
                return "atividades"
            if self._is_contrato_basico_page():
                last_stage = "contrato_basico"
                if parar_em == "contrato":
                    return last_stage
            current = self._current_step()
            if current in {"contrato", "contratante", "pre_requisito"}:
                last_stage = current
            if self._read_retification_description() or self._capture_retification_activities():
                return "atividades"
            if self._click_alterar_contrato_if_present():
                last_stage = "contrato"
                continue
            if not self._click_retification_salvar_avancar():
                break
            wait_until_not_busy(self.page, 15000)
            wait_small(self.page, 900)
        return last_stage
    def _open_rrt_result_detail_link(self, numero_rrt: str) -> bool:
        selectors = [
            'a#detalhar[href*="/visualizar"]',
            'a[title="Visualizar RRT"][href*="/visualizar"]',
            'span#numero a[href*="/visualizar"]',
            'a[href*="/visualizar"]:has-text("Detalhar")',
        ]
        for selector in selectors:
            try:
                loc = self.page.locator(selector).first
                loc.wait_for(state="visible", timeout=3000)
                href = str(loc.get_attribute("href", timeout=1500) or "")
                if href:
                    self.page.goto(urljoin(self.page.url, href), wait_until="domcontentloaded")
                    return True
                loc.scroll_into_view_if_needed(timeout=2000)
                loc.click(timeout=2500, force=True)
                self._sync_active_page()
                return True
            except Exception:
                continue
        return False
    @staticmethod
    def _extract_detail_value(body: str, label: str, stops: List[str]) -> str:
        stop_pattern = "|".join(re.escape(value) for value in stops)
        match = re.search(
            rf"{re.escape(label)}\s*:?\s*(.+?)(?=\s+(?:{stop_pattern})\s*:|$)",
            body,
            re.I,
        )
        return normalize_spaces(match.group(1)) if match else ""
    def _open_rrt_detail(self, cpf: str, senha: str, numero_rrt: str) -> Dict[str, object]:
        """Open RRT > Pesquisar RRT > Filtrar > Detalhar without starting retification."""
        self._flow_deadline = time.monotonic() + self.flow_timeout_min * 60
        numero_rrt = normalize_spaces(numero_rrt)
        if not numero_rrt:
            raise ValueError("Informe o numero da RRT para consultar.")
        self.login(cpf, senha)
        self._session_watchdog()
        self._click_visible_exact(["RRT"], required=True)
        wait_small(self.page, 450)
        self._click_visible_exact(["Pesquisar RRT"], required=True)
        wait_until_not_busy(self.page, 12000)
        self._wait_body_contains(["Filtrar RRT"], timeout_ms=15000)
        number_selectors = [
            "#inputNumero",
            'input[name="numero"]',
            'input[title*="RRT" i]',
            'input[id*="numero" i]',
            'input[name*="numero" i]',
            'input[placeholder*="RRT" i]',
            'input[id*="rrt" i]',
            'input[name*="rrt" i]',
            'input[id*="registro" i]',
            'input[name*="registro" i]',
        ]
        if not fill_first_verified(
            self.page,
            number_selectors,
            numero_rrt,
            required=False,
            field_name="numero da RRT",
        ):
            debug = save_debug(self.page, "retificacao_pesquisa_numero_nao_encontrado")
            raise RuntimeError(f"Nao encontrei o campo Numero do RRT na pesquisa. debug={debug}")
        self._click_visible_exact(["Filtrar"], required=True)
        wait_until_not_busy(self.page, 15000)
        body = self._wait_body_contains([numero_rrt], timeout_ms=18000)
        if numero_rrt not in body:
            debug = save_debug(self.page, "retificacao_resultado_nao_encontrado")
            raise RuntimeError(f"A RRT {numero_rrt} nao apareceu no resultado da pesquisa. debug={debug}")
        if not self._open_rrt_result_detail_link(numero_rrt):
            if not self._click_visible_exact(["Detalhar"], required=False):
                self._click_visible_exact([numero_rrt], required=True)
            self._sync_active_page()
        wait_until_not_busy(self.page, 15000)
        body = self._wait_body_contains(["Retificar RRT", "Status do RRT", "Boletos"], timeout_ms=18000)
        normalized_body = normalize_cmp(body)
        if "retificar rrt" not in normalized_body and "status do rrt" not in normalized_body:
            if "detalhar" in normalized_body and self._click_visible_exact(["Detalhar"], required=False):
                wait_until_not_busy(self.page, 15000)
                body = self._wait_body_contains(["Retificar RRT", "Status do RRT", "Boletos"], timeout_ms=18000)
                normalized_body = normalize_cmp(body)
        if "retificar rrt" not in normalized_body and "status do rrt" not in normalized_body:
            debug = save_debug(self.page, "retificacao_detalhamento_nao_encontrado")
            raise RuntimeError(f"Nao consegui abrir o detalhamento da RRT {numero_rrt}. debug={debug}")
        labels = [
            "Modalidade",
            "Modalidade de RRT",
            "Forma de Registro",
            "Data Registro",
            "Data de Cadastro",
            "Contratante",
            "Status do RRT",
            "Tempestividade",
        ]
        modalidade = self._extract_detail_value(body, "Modalidade de RRT", labels)
        if not modalidade:
            modalidade = self._extract_detail_value(body, "Modalidade", labels)
        if not modalidade:
            title_match = re.search(r"RRT\s+(M[IÍ]NIMO|SIMPLES|M[UÚ]LTIPLO(?:\s+MENSAL)?)\s*:", body, re.I)
            if title_match:
                modalidade = f"RRT {normalize_spaces(title_match.group(1)).upper()}"
        modalidade_cmp = normalize_cmp(modalidade or "")
        if "rrt minimo" in modalidade_cmp:
            modalidade = "RRT MÍNIMO"
        elif "rrt simples" in modalidade_cmp:
            modalidade = "RRT SIMPLES"
        elif "rrt multiplo mensal" in modalidade_cmp:
            modalidade = "RRT MÚLTIPLO MENSAL"
        elif "rrt multiplo" in modalidade_cmp:
            modalidade = "RRT MÚLTIPLO"
        elif modalidade and "forma de participacao" in modalidade_cmp:
            modalidade = normalize_spaces(re.split(r"Forma de Participa[cç][aã]o", modalidade, maxsplit=1, flags=re.I)[0])
        status_text = self._extract_detail_value(body, "Status do RRT", labels)
        if not status_text:
            status_match = re.search(
                rf"RRT\s+[^\n:]+:\s*{re.escape(numero_rrt)}\s*-\s*(.+?)(?=\s+Respons[áa]vel|\s+Detalhes do RRT|$)",
                body,
                re.I,
            )
            if status_match:
                status_text = normalize_spaces(status_match.group(1))
        normalized_status = normalize_cmp(status_text or body)
        count_match = re.search(r"(\d+)\s+retifica[cç][aã]o", normalize_cmp(body), re.I)
        snapshot: Dict[str, object] = {
            "numero_rrt": numero_rrt,
            "modalidade": modalidade,
            "status": "baixada" if "baixad" in normalized_status else "ativa",
            "status_portal": status_text,
            "retificacoes": int(count_match.group(1)) if count_match else 0,
            "fields": {},
            "atividades": [],
            "completude": "parcial",
            "stage": "detalhamento",
            "read_only": True,
            "homologated": False,
            "automation_release": "blocked_pending_wizard_homologation",
            "captured_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "url": self.page.url,
            "debug_path": save_debug(self.page, "retificacao_detalhamento"),
        }
        snapshot["snapshot_hash"] = snapshot_hash(snapshot)
        return snapshot
    def consultar_retificacao(self, cpf: str, senha: str, numero_rrt: str) -> Dict[str, object]:
        """Return an auditable read-only snapshot and stop at the RRT detail page."""
        return self._open_rrt_detail(cpf, senha, numero_rrt)
    def consultar_aprovacao(self, cpf: str, senha: str, numero_rrt: str) -> Dict[str, object]:
        """Check the prominent detail-page registration line without changing the RRT."""
        snapshot = self._open_rrt_detail(cpf, senha, numero_rrt)
        snapshot.update(parse_rrt_registration_status(self._body_text()))
        snapshot.update(
            {
                "operation": "consulta_aprovacao",
                "read_only": True,
                "debug_path": save_debug(self.page, "consulta_aprovacao"),
            }
        )
        return snapshot
    @staticmethod
    def _is_pdf_bytes(data: bytes) -> bool:
        return bool(data and data[:4096].lstrip().startswith(b"%PDF"))
    def _save_official_pdf_bytes(self, data: bytes, destination: Path) -> str:
        if not self._is_pdf_bytes(data):
            raise RuntimeError("O arquivo recebido do SICCAU nao possui assinatura PDF valida.")
        destination = destination.resolve()
        destination.parent.mkdir(parents=True, exist_ok=True)
        temporary = destination.with_name(destination.name + ".partial")
        temporary.write_bytes(data)
        temporary.replace(destination)
        return str(destination)
    def _save_official_pdf_download(self, download: Download, destination: Path) -> str:
        destination = destination.resolve()
        destination.parent.mkdir(parents=True, exist_ok=True)
        temporary = destination.with_name(destination.name + ".partial")
        download.save_as(str(temporary))
        data = temporary.read_bytes()
        if not self._is_pdf_bytes(data):
            temporary.unlink(missing_ok=True)
            raise RuntimeError("O download do SICCAU nao possui assinatura PDF valida.")
        temporary.replace(destination)
        return str(destination)
    def _baixar_rrt_pdf_oficial(self, destination: Path) -> str:
        """Download the official RRT PDF after the detail page confirms approval."""
        destination = destination.resolve()
        if destination.suffix.lower() != ".pdf":
            destination = destination.with_suffix(".pdf")
        responses: List[Any] = []
        def remember_response(response: Any) -> None:
            try:
                url = str(response.url or "").lower()
                ctype = str(response.headers.get("content-type", "") or "").lower()
                disp = str(response.headers.get("content-disposition", "") or "").lower()
                if "pdf" in ctype or "attachment" in disp or "imprime" in url or "pdf" in url:
                    responses.append(response)
            except Exception:
                pass
        self.context.on("response", remember_response)
        pages_before = list(self.context.pages)
        clicked = False
        try:
            try:
                with self.page.expect_download(timeout=9000) as download_info:
                    clicked = self._click_visible_contains(["Imprimir RRT"], required=True)
                return self._save_official_pdf_download(download_info.value, destination)
            except Exception:
                if not clicked:
                    clicked = self._click_visible_contains(["Imprimir RRT"], required=True)
            wait_until_not_busy(self.page, 12000)
            wait_small(self.page, 1800)
            for response in reversed(responses):
                try:
                    data = response.body()
                    if self._is_pdf_bytes(data):
                        return self._save_official_pdf_bytes(data, destination)
                except Exception:
                    continue
            pages = [page for page in self.context.pages if page not in pages_before] + list(self.context.pages)
            seen_urls: set[str] = set()
            for page in reversed(pages):
                try:
                    url = str(page.url or "")
                except Exception:
                    continue
                if not url or url in seen_urls:
                    continue
                seen_urls.add(url)
                if not any(token in url.lower() for token in ("pdf", "imprime", "visualizar", "relatorio")):
                    continue
                try:
                    response = self.context.request.get(url, timeout=12000)
                    if response.ok and self._is_pdf_bytes(response.body()):
                        return self._save_official_pdf_bytes(response.body(), destination)
                except Exception:
                    continue
        finally:
            try:
                self.context.remove_listener("response", remember_response)
            except Exception:
                pass
        debug = save_debug(self.page, "imprimir_rrt_pdf_nao_capturado")
        raise RuntimeError(f"O SICCAU indicou aprovacao, mas o PDF oficial nao foi capturado. debug={debug}")
    def baixar_rrt_aprovada(self, cpf: str, senha: str, numero_rrt: str, destination: Path) -> Dict[str, object]:
        """Re-check approval and download the official PDF selected by the user."""
        snapshot = self.consultar_aprovacao(cpf, senha, numero_rrt)
        if not snapshot.get("approved"):
            raise RuntimeError("A RRT ainda nao esta aprovada; o PDF oficial nao foi solicitado.")
        pdf_path = self._baixar_rrt_pdf_oficial(destination)
        snapshot.update(
            {
                "operation": "download_rrt_aprovada",
                "pdf_central": pdf_path,
                "pdf_path": pdf_path,
                "downloaded": True,
            }
        )
        return snapshot
    def inspecionar_retificacao(
        self,
        cpf: str,
        senha: str,
        numero_rrt: str,
        *,
        parar_em: str = "detalhamento",
    ) -> Dict[str, object]:
        """Opt-in future diagnostics. Never submit a retification."""
        allowed = {"detalhamento", "editor", "pre-requisito", "contrato", "atividades", "antes-confirmar"}
        if parar_em not in allowed:
            raise ValueError(f"Parada de inspecao desconhecida: {parar_em}")
        snapshot = self._open_rrt_detail(cpf, senha, numero_rrt)
        if parar_em == "detalhamento":
            return snapshot
        if not self._click_retificar_rrt_from_detail():
            debug = save_debug(self.page, "retificacao_botao_detalhamento_nao_encontrado")
            raise RuntimeError(f"Botao Retificar RRT nao encontrado no detalhamento. debug={debug}")
        wait_until_not_busy(self.page, 15000)
        wait_small(self.page, 900)
        snapshot.update(
            {
                "stage": "editor",
                "url": self.page.url,
                "debug_path": save_debug(self.page, "retificacao_editor"),
            }
        )
        if parar_em in {"editor", "pre-requisito"}:
            snapshot["snapshot_hash"] = snapshot_hash(snapshot)
            return snapshot
        cancel_status = ""
        warnings: List[str] = []
        try:
            stage = self._advance_retification_to_readable_editor(parar_em)
            visual_snapshot = getattr(self, "_retification_visual_snapshot", {}) or {}
            visual_fields = visual_snapshot.get("fields") if isinstance(visual_snapshot.get("fields"), dict) else {}
            description = normalize_spaces(str(visual_fields.get("descricao_servico", "") or "")) or self._read_retification_description()
            activities = visual_snapshot.get("atividades") if isinstance(visual_snapshot.get("atividades"), list) else []
            if not activities:
                activities = self._capture_retification_activities()
            if not description:
                warnings.append("descricao_servico_nao_lida")
            if not activities:
                warnings.append("atividades_nao_lidas")
            complete = (
                "completa"
                if description and activities and stage in {"atividades", "contrato", "contrato_basico", "visualizacao_final"}
                else "parcial"
            )
            debug_path = visual_snapshot.get("debug_path") if isinstance(visual_snapshot.get("debug_path"), dict) else None
            if not debug_path:
                debug_path = save_debug(self.page, "retificacao_editor_atividades")
            snapshot.update(
                {
                    "stage": stage,
                    "url": self.page.url,
                    "fields": {"descricao_servico": description},
                    "atividades": activities,
                    "fluxo": "retificacao_inspecao",
                    "origem_dados": "editor_siccau",
                    "completude": complete,
                    "capture_warnings": warnings,
                    "debug_path": debug_path,
                }
            )
            if isinstance(visual_snapshot.get("raw_visual_text"), str):
                snapshot["raw_visual_text"] = visual_snapshot["raw_visual_text"]
            return snapshot
        except Exception as exc:
            warnings.append(str(exc))
            snapshot.update(
                {
                    "stage": "inspecao_interrompida",
                    "url": self.page.url,
                    "fields": {"descricao_servico": self._read_retification_description()},
                    "atividades": self._capture_retification_activities(),
                    "fluxo": "retificacao_inspecao",
                    "origem_dados": "editor_siccau",
                    "completude": "parcial",
                    "capture_warnings": warnings,
                    "inspection_error": str(exc),
                    "debug_path": save_debug(self.page, "retificacao_inspecao_interrompida"),
                }
            )
            return snapshot
        finally:
            if parar_em in {"contrato", "atividades", "antes-confirmar"}:
                cancel_status = self._cancel_retification_draft()
                snapshot["cancel_status"] = cancel_status
                snapshot["snapshot_hash"] = snapshot_hash(snapshot)
    def executar_retificacao(
        self,
        cpf: str,
        senha: str,
        proposal: Dict[str, object],
        *,
        parar_antes_confirmar: bool = False,
    ) -> Dict[str, object]:
        """Apply an approved activity/description diff and optionally submit it."""
        self._retification_submission_started = False
        numero_rrt = normalize_spaces(str(proposal.get("numero_rrt", "")))
        baseline = proposal.get("baseline_record", {})
        desired = proposal.get("desired", {})
        if not numero_rrt:
            raise ValueError("Numero da RRT ausente na proposta de retificacao.")
        if not isinstance(baseline, dict) or str(baseline.get("completude", "")).lower() != "completa":
            raise ValueError("A proposta precisa de uma ficha completa lida do editor do SICCAU.")
        baseline_number = normalize_spaces(str(baseline.get("numero_rrt", "")))
        if baseline_number and baseline_number != numero_rrt:
            raise ValueError("O numero da proposta difere da ficha completa usada como base.")
        if not isinstance(desired, dict):
            raise ValueError("Estado desejado ausente na proposta de retificacao.")
        baseline_activities = baseline.get("atividades", [])
        desired_activities = desired.get("atividades", [])
        if not isinstance(baseline_activities, list) or not isinstance(desired_activities, list):
            raise ValueError("Lista de atividades invalida na proposta de retificacao.")
        desired_description = normalize_spaces(str(desired.get("descricao_servico", "")))
        if not desired_description:
            raise ValueError("A descricao do servico nao pode ficar vazia.")
        justification = normalize_spaces(str(proposal.get("justificativa", "")))
        if not justification:
            raise ValueError("Informe a justificativa obrigatoria da retificacao.")
        change_plan = validate_activity_change(baseline_activities, desired_activities)
        baseline_description = normalize_spaces(str(baseline.get("descricao_servico", "")))
        description_changed = baseline_description != desired_description
        if not change_plan["remove"] and not change_plan["add"] and not description_changed:
            raise ValueError("A proposta nao possui alteracoes.")
        if not parar_antes_confirmar and proposal.get("automatic_submission_enabled") is not True:
            raise ValueError("Envio real bloqueado: a interface nao registrou a confirmacao explicita.")
        detail = self._open_rrt_detail(cpf, senha, numero_rrt)
        expected_modality = normalize_cmp(str(proposal.get("modalidade", "")))
        current_modality = normalize_cmp(str(detail.get("modalidade", "")))
        if expected_modality and current_modality and expected_modality != current_modality:
            raise RuntimeError(
                f"A modalidade mudou desde a inspecao ({proposal.get('modalidade', '')} -> {detail.get('modalidade', '')})."
            )
        if str(detail.get("status", "")).lower() in {"baixada", "baixa", "encerrada"}:
            raise RuntimeError("RRT baixada nao pode ser retificada automaticamente.")
        if int(detail.get("retificacoes", 0) or 0) >= 10:
            raise RuntimeError("O limite de 10 retificacoes do RRT inicial foi atingido.")
        if not self._click_retificar_rrt_from_detail():
            debug = save_debug(self.page, "retificacao_real_botao_nao_encontrado")
            raise RuntimeError(f"Botao Retificar RRT nao encontrado no detalhamento. debug={debug}")
        wait_until_not_busy(self.page, 15000)
        wait_small(self.page, 900)
        stage = self._advance_retification_to_readable_editor("atividades")
        if stage != "atividades" or not self._is_contrato_obra_atividades_page():
            debug = save_debug(self.page, "retificacao_real_editor_atividades_nao_abriu")
            raise RuntimeError(f"A tela homologada de atividades nao abriu. etapa={stage}; debug={debug}")
        current_activities = self._capture_retification_activities()
        current_description = self._read_retification_description()
        live_record = {"atividades": current_activities, "descricao_servico": current_description}
        if retification_record_hash(live_record) != retification_record_hash(baseline):
            debug = save_debug(self.page, "retificacao_real_estado_divergente")
            raise RuntimeError(
                "A RRT mudou desde a ultima inspecao. Inspecione novamente antes de retificar. "
                f"debug={debug}"
            )
        applied = self._apply_retification_activity_diff(current_activities, desired_activities)
        if description_changed and not self._set_descricao(desired_description):
            debug = save_debug(self.page, "retificacao_real_descricao_nao_preenchida")
            raise RuntimeError(f"Nao consegui atualizar a descricao do servico. debug={debug}")
        after_activities = self._capture_retification_activities()
        after_description = self._read_retification_description()
        desired_record = {"atividades": desired_activities, "descricao_servico": desired_description}
        after_record = {"atividades": after_activities, "descricao_servico": after_description}
        if retification_record_hash(after_record) != retification_record_hash(desired_record):
            debug = save_debug(self.page, "retificacao_real_diff_nao_confirmado")
            raise RuntimeError(f"O editor nao refletiu integralmente o diff aprovado. debug={debug}")
        self._advance_retification_to_final_review()
        if not self._fill_retification_justification(justification):
            debug = save_debug(self.page, "retificacao_real_justificativa_nao_encontrada")
            raise RuntimeError(f"Nao consegui preencher a justificativa obrigatoria. debug={debug}")
        debug_before = save_debug(self.page, "retificacao_pronta_antes_confirmar")
        result: Dict[str, object] = {
            "numero_rrt": numero_rrt,
            "modalidade": detail.get("modalidade", ""),
            "status": "ready_before_confirmation",
            "submitted": False,
            "confirmed": False,
            "stage": "antes_confirmar",
            "diff": proposal.get("diff", []),
            "applied": applied,
            "fields": {"descricao_servico": desired_description},
            "atividades": desired_activities,
            "completude": "completa",
            "origem_dados": "retificacao_editor_siccau",
            "captured_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "debug_path": debug_before,
        }
        if parar_antes_confirmar:
            result["cancel_status"] = self._cancel_retification_draft()
            return result
        self._turn_on_switch_near_text("Declaro para os devidos fins", required=True)
        self._retification_submission_started = True
        self._click_concluir_retificacao_rrt(required=True)
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, 1200)
        self._click_visible_contains(["Sim", "Confirmar", "OK"], required=False)
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, 1200)
        body = self._body_text()
        registration = parse_rrt_registration_status(body)
        result.update(registration)
        result.update(
            {
                "status": "submitted",
                "submitted": True,
                "confirmed": bool(registration.get("status_text_found")),
                "stage": "enviado",
                "debug_path": save_debug(self.page, "retificacao_resultado_final"),
            }
        )
        result["comprovante_pdf"] = self._baixar_comprovante_retificacao(numero_rrt)
        return result
    def _retification_activity_cards(self) -> Locator:
        return self.page.locator(".alert.bg-white.border.shadow.mt-1").filter(
            has_text=re.compile(r"Grupo\s*:", re.I)
        ).filter(has_text=re.compile(r"Atividade\s*:", re.I))
    def _remove_retification_activity_at(self, index: int) -> None:
        cards = self._retification_activity_cards()
        before = cards.count()
        if index < 0 or index >= before:
            raise RuntimeError(f"Cartao de atividade {index} nao existe mais no editor.")
        card = cards.nth(index)
        button = card.locator("button.btn-danger:has(.fa-times), button:has(.fa-times)").first
        button.scroll_into_view_if_needed(timeout=2500)
        button.click(timeout=3500, force=True)
        wait_small(self.page, 500)
        try:
            modal = self.page.locator(
                "ngb-modal-window,.modal.show,[role='dialog'],.swal2-popup"
            ).filter(has_text=re.compile(r"confirm|excluir|remover|sim", re.I)).first
            if modal.is_visible(timeout=800):
                for label in ["Sim", "Confirmar", "OK"]:
                    try:
                        modal.get_by_text(re.compile(rf"^\s*{re.escape(label)}\s*$", re.I)).first.click(
                            timeout=1000,
                            force=True,
                        )
                        break
                    except Exception:
                        continue
        except Exception:
            pass
        wait_until_not_busy(self.page, 10000)
        wait_small(self.page, 700)
        if self._retification_activity_cards().count() >= before:
            raise RuntimeError("O SICCAU nao confirmou a exclusao da atividade.")
    def _apply_retification_activity_diff(
        self,
        current: Sequence[Mapping[str, object]],
        desired: Sequence[Mapping[str, object]],
    ) -> Dict[str, object]:
        plan = validate_activity_change(current, desired)
        for item in sorted(plan["remove"], key=lambda value: int(value["index"]), reverse=True):
            self._remove_retification_activity_at(int(item["index"]))
        grouped: Dict[str, List[ActivityChoice]] = {"projeto": [], "execucao": []}
        for item in plan["add"]:
            activity = item["activity"]
            group = str(activity.get("grupo", ""))
            grouped.setdefault(group, []).append(
                ActivityChoice(
                    code=str(activity.get("codigo", "")),
                    quantity=str(activity.get("quantidade", "")),
                    unit=str(activity.get("unidade", "")),
                )
            )
        if grouped.get("projeto"):
            self._vincular_atividades("Projeto", grouped["projeto"])
        if grouped.get("execucao"):
            self._vincular_atividades("Execucao", grouped["execucao"])
        return {
            "removed": len(plan["remove"]),
            "added": len(plan["add"]),
            "unchanged": len(plan["unchanged"]),
        }
    def _advance_retification_to_final_review(self) -> None:
        for _ in range(6):
            wait_until_not_busy(self.page, 12000)
            wait_small(self.page, 700)
            if self._has_retification_final_controls():
                return
            if not self._click_retification_salvar_avancar():
                break
        debug = save_debug(self.page, "retificacao_revisao_final_nao_abriu")
        raise RuntimeError(f"Nao consegui chegar a revisao final da retificacao. debug={debug}")
    def _fill_retification_justification(self, justification: str) -> bool:
        selectors = [
            'textarea[id*="justific" i]',
            'textarea[name*="justific" i]',
            'textarea[ng-reflect-name*="justific" i]',
            'input[id*="justific" i]',
            'input[name*="justific" i]',
            'textarea[id*="motivo" i]',
            'textarea[name*="motivo" i]',
        ]
        for selector in selectors:
            try:
                loc = self.page.locator(selector).first
                loc.wait_for(state="visible", timeout=1200)
                loc.fill(justification, timeout=2500)
                return normalize_cmp(justification) in normalize_cmp(loc.input_value(timeout=1200))
            except Exception:
                continue
        return fill_by_label(
            self.page,
            ["Justificativa", "Motivo da Retificacao", "Motivo da Retificação"],
            justification,
            required=False,
        )
    def _click_concluir_retificacao_rrt(self, required: bool = True) -> bool:
        if self._click_visible_contains(
            ["Concluir Retificacao RRT", "Concluir Retificação RRT"],
            required=False,
        ):
            return True
        if required:
            debug = save_debug(self.page, "concluir_retificacao_nao_clicado")
            raise RuntimeError(f"Nao consegui clicar em Concluir Retificacao RRT. debug={debug}")
        return False
    def _baixar_comprovante_retificacao(self, numero_rrt: str) -> str:
        """Save only a real portal download when a retification receipt is offered."""
        for label in ["Baixar PDF", "Gerar PDF", "Imprimir RRT", "Comprovante"]:
            try:
                with self.page.expect_download(timeout=4500) as download_info:
                    if not click_button_like(self.page, [label], required=False):
                        continue
                download = download_info.value
                destination = unique_path(
                    OUT_DIR / f"{sanitize_filename(numero_rrt)}__retificacao__comprovante__{time.strftime('%Y%m%d_%H%M%S')}.pdf"
                )
                download.save_as(str(destination))
                data = destination.read_bytes()
                if data[:4096].lstrip().startswith(b"%PDF"):
                    return str(destination)
                destination.unlink(missing_ok=True)
            except Exception:
                pass
        return ""
    # ------------------------------------------------------------------
    # Descrição (CKEditor)
    # ------------------------------------------------------------------
    def _set_descricao(self, text: str) -> bool:
        """Preenche o CKEditor e confirma que Angular aceitou o valor."""
        text = str(text or "").strip()
        if not text:
            return False
        selectors = ['div.ck-editor__editable[contenteditable="true"]', '[contenteditable="true"]']
        expected = normalize_spaces(text)[:30].lower()
        def state() -> Dict[str, object]:
            try:
                return self.page.evaluate(r"""
                    () => {
                      const editable = document.querySelector('div.ck-editor__editable[contenteditable="true"],[contenteditable="true"]');
                      const host = document.querySelector('ckeditor#descricaoServico0,ckeditor[ng-reflect-name*="descricaoServico"],ckeditor[id*="descricaoServico" i],ckeditor[required]');
                      const attr = name => host ? (host.getAttribute(name) || '') : '';
                      return {
                        text: (editable && (editable.innerText || editable.textContent || '').trim()) || '',
                        model: attr('ng-reflect-model') || attr('ng-reflect-ng-model') || attr('ng-reflect-value'),
                        cls: host ? String(host.className || '') : '',
                        hostFound: !!host
                      };
                    }
                """)
            except Exception:
                return {}
        def has_visible_text() -> bool:
            got = normalize_spaces(str(state().get("text", ""))).lower()
            return bool(expected and expected in got)
        def has_accepted_text() -> bool:
            st = state()
            got = normalize_spaces(str(st.get("text", ""))).lower()
            if not (expected and expected in got):
                return False
            if not st.get("hostFound"):
                return True
            model = normalize_spaces(str(st.get("model", ""))).lower()
            cls = str(st.get("cls", "")).lower()
            return expected in model or "ng-invalid" not in cls
        def clear_editor(loc: Locator) -> None:
            loc.scroll_into_view_if_needed(timeout=1500)
            loc.click(timeout=2000, force=True)
            try:
                self.page.keyboard.press("Control+A")
                wait_small(self.page, 120)
                self.page.keyboard.press("Backspace")
                wait_small(self.page, 120)
            except Exception:
                pass
        # 1) User-like typing. Input.insertText can update only the DOM in this CKEditor build.
        try:
            loc = first_visible(self.page, selectors, timeout=3500)
            if loc:
                clear_editor(loc)
                lines = text.splitlines() or [text]
                for idx, line in enumerate(lines):
                    if line:
                        self.page.keyboard.type(line[:5000], delay=1)
                    if idx != len(lines) - 1:
                        self.page.keyboard.press("Enter")
                try:
                    self.page.keyboard.press("Tab")
                except Exception:
                    pass
                wait_small(self.page, 900)
                if has_accepted_text():
                    return True
        except Exception:
            pass
        # 2) Paste event, which CKEditor usually maps into its internal model.
        try:
            loc = first_visible(self.page, selectors, timeout=1500)
            if loc:
                clear_editor(loc)
                pasted = self.page.evaluate(r"""
                    value => {
                      const el = document.querySelector('div.ck-editor__editable[contenteditable="true"],[contenteditable="true"]');
                      if (!el || typeof ClipboardEvent === 'undefined' || typeof DataTransfer === 'undefined') return false;
                      el.focus();
                      const dt = new DataTransfer();
                      dt.setData('text/plain', String(value || ''));
                      const ev = new ClipboardEvent('paste', {bubbles:true, cancelable:true, clipboardData: dt});
                      el.dispatchEvent(ev);
                      return true;
                    }
                """, text)
                wait_small(self.page, 900)
                if pasted and has_accepted_text():
                    return True
        except Exception:
            pass
        # 3) Angular debug / CKEditor instance fallback.
        try:
            changed = self.page.evaluate(r"""
                value => {
                  const host = document.querySelector('ckeditor#descricaoServico0,ckeditor[ng-reflect-name*="descricaoServico"],ckeditor[id*="descricaoServico" i],ckeditor[required]');
                  const el = document.querySelector('div.ck-editor__editable[contenteditable="true"],[contenteditable="true"]');
                  if (!host && !el) return false;
                  const esc = s => {
                    const div = document.createElement('div');
                    div.textContent = s || ' ';
                    return div.innerHTML;
                  };
                  const html = String(value || '').split(/\r?\n/).map(line => '<p>' + esc(line) + '</p>').join('');
                  const comps = [];
                  const editors = [];
                  const addComp = obj => { if (obj && !comps.includes(obj)) comps.push(obj); };
                  const addEditor = obj => {
                    if (obj && typeof obj.setData === 'function' && typeof obj.getData === 'function' && !editors.includes(obj)) {
                      editors.push(obj);
                    }
                  };
                  try { if (window.ng && typeof window.ng.getComponent === 'function') addComp(window.ng.getComponent(host)); } catch (e) {}
                  try {
                    if (window.ng && typeof window.ng.probe === 'function') {
                      const probe = window.ng.probe(host);
                      if (probe) addComp(probe.componentInstance);
                    }
                  } catch (e) {}
                  for (const cmp of comps.slice()) {
                    addEditor(cmp && cmp.editorInstance);
                    addEditor(cmp && cmp.instance);
                    addEditor(cmp && cmp.editor);
                    try {
                      for (const key of Object.keys(cmp || {})) addEditor(cmp[key]);
                    } catch (e) {}
                  }
                  let changed = false;
                  let data = html;
                  for (const editor of editors) {
                    try {
                      editor.setData(html);
                      data = editor.getData ? editor.getData() : html;
                      try { editor.editing.view.focus(); } catch (e) {}
                      changed = true;
                    } catch (e) {}
                  }
                  for (const cmp of comps) {
                    try { if (typeof cmp.cvaOnChange === 'function') cmp.cvaOnChange(data); } catch (e) {}
                    try { if (typeof cmp.cvaOnTouched === 'function') cmp.cvaOnTouched(); } catch (e) {}
                  }
                  for (const target of [el, host]) {
                    if (!target) continue;
                    try { target.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'insertText', data: String(value || '')})); } catch (e) {}
                    try { target.dispatchEvent(new Event('change', {bubbles:true})); } catch (e) {}
                    try { target.dispatchEvent(new Event('blur', {bubbles:true})); } catch (e) {}
                  }
                  return changed;
                }
            """, text)
            wait_small(self.page, 900)
            if changed and has_accepted_text():
                return True
        except Exception:
            pass
        # 4) Last resort: DOM text only. This keeps the visible field populated for diagnostics.
        try:
            ok = self.page.evaluate(r"""
                value => {
                  const el = document.querySelector('div.ck-editor__editable[contenteditable="true"],[contenteditable="true"]');
                  if (!el) return false;
                  el.focus();
                  el.innerHTML = '';
                  for (const line of String(value || '').split(/\r?\n/)) {
                    const p = document.createElement('p');
                    p.textContent = line || ' ';
                    el.appendChild(p);
                  }
                  el.dispatchEvent(new InputEvent('input', {bubbles:true, inputType:'insertText', data:String(value || '')}));
                  el.dispatchEvent(new Event('change', {bubbles:true}));
                  el.dispatchEvent(new Event('blur', {bubbles:true}));
                  return true;
                }
            """, text)
            wait_small(self.page, 600)
            return bool(ok and (has_accepted_text() or has_visible_text()))
        except Exception:
            return False
    def _fill_dados_contrato_basico(self, form: RRTForm) -> None:
        """Preenche a subetapa 'Dados do Contrato' com fallbacks robustos."""
        logger.info("Preenchendo dados básicos do contrato")
        wait_until_not_busy(self.page, 10000)
        wait_small(self.page, 700)
        # IDs/names variam entre builds do CAU; tentamos seletores diretos primeiro.
        fill_first_force(self.page, [
            'input#numeroContrato', 'input#inputNumeroContrato', 'input[name="numeroContrato"]',
            'input[formcontrolname="numeroContrato"]', 'input[ng-reflect-name="numeroContrato"]',
            'input[id*="numeroContrato" i]', 'input[name*="numero" i]'
        ], form.numero_contrato, required=False)
        # Fallback visual inicial: número e 3 datas. Depois os calendários são
        # reaplicados pelo componente real para garantir ngModel correto.
        fill_contract_details_by_visual_order(self.page, form)
        wait_small(self.page, 350)
        # Calendários Angular do CAU: para Previsão de término, só o valor visual
        # no input pode não bastar; é necessário atualizar o componente calendar.
        ensure_calendar_value(self.page, "dataCelebracao", form.data_celebracao, required=False)
        try:
            self.page.keyboard.press("Tab")
        except Exception:
            pass
        wait_small(self.page, 250)
        ensure_calendar_value(self.page, "dataInicioServico", form.data_inicio, required=False)
        try:
            self.page.keyboard.press("Tab")
        except Exception:
            pass
        wait_small(self.page, 250)
        ensure_calendar_value(self.page, "dataPrevisao", form.previsao_termino, required=False)
        ensure_previsao_termino_strong(self.page, form.previsao_termino, required=False)
        try:
            self.page.keyboard.press("Tab")
        except Exception:
            pass
        wait_small(self.page, 800)
        # Preenche o valor de honorários e ignora totalmente o campo de justificativa.
        set_valor_zero_e_doacao(self.page, valor=form.valor_honorarios or "130,68", required=False)
        wait_small(self.page, 500)
    def _anexar_comprovante_extemporaneo(self, form: RRTForm) -> bool:
        """Anexa o documento exigido pelo SICCAU quando a data de início já passou."""
        try:
            data_inicio = datetime.strptime(str(form.data_inicio or "").strip(), "%d/%m/%Y").date()
            extemporanea = data_inicio < datetime.now().date()
        except (TypeError, ValueError):
            extemporanea = False

        raw_path = str(form.arquivo_comprovante_extemporaneo or "").strip()
        if not raw_path:
            if extemporanea:
                raise RuntimeError(
                    "A data de inicio torna esta RRT extemporanea. O SICCAU exige um documento "
                    "comprobatorio da atividade. Selecione o comprovante no modulo Anti-chamas "
                    "antes de emitir a RRT."
                )
            return False

        attachment = Path(raw_path).expanduser().resolve()
        if not attachment.is_file():
            raise RuntimeError(f"Comprovante da RRT extemporanea nao encontrado: {attachment}")
        allowed = {".doc", ".pdf", ".txt", ".jpeg", ".jpg", ".png", ".gif", ".dwg"}
        if attachment.suffix.lower() not in allowed:
            raise RuntimeError(
                "Formato invalido para o comprovante extemporaneo. Use DOC, PDF, TXT, JPG, "
                "JPEG, PNG, GIF ou DWG."
            )
        if attachment.stat().st_size > 2 * 1024 * 1024:
            raise RuntimeError("O comprovante da RRT extemporanea excede o limite de 2 MB do SICCAU.")

        try:
            body = self._body_text()
            if attachment.name.lower() in body.lower():
                logger.info("Comprovante extemporaneo ja anexado: %s", attachment.name)
                return True
        except Exception:
            pass

        file_input = self.page.locator(
            'gerenciador-arquivos input[type="file"], upload input[type="file"], input[type="file"]'
        ).first
        try:
            file_input.wait_for(state="attached", timeout=5000)
            file_input.set_input_files(str(attachment), timeout=8000)
        except Exception as exc:
            debug = save_debug(self.page, "comprovante_extemporaneo_nao_anexado")
            raise RuntimeError(
                f"O campo de arquivo apareceu, mas nao consegui anexar {attachment.name}. "
                f"debug={debug}"
            ) from exc
        wait_until_not_busy(self.page, 15000)
        wait_small(self.page, 1200)
        logger.info("Comprovante da RRT extemporanea anexado: %s", attachment.name)
        return True

    def _preencher_salvar_contrato_basico(self, form: RRTForm) -> None:
        """Preenche e salva a subetapa final de Dados do Contrato.
        Usada tanto no fluxo normal (depois das atividades) quanto quando o portal
        reabre um rascunho já parado nesta tela.
        """
        self._check_deadline("dados básicos do contrato")
        self._session_watchdog()
        # Só tenta preencher número/datas/valor quando a subetapa correta estiver aberta.
        # No RRT Simples, se a descrição/acessibilidade impedir o avanço, a página
        # permanece na tela de atividades; sem esta checagem o erro aparecia como
        # falha no Valor/Honorários, o que era enganoso.
        deadline = time.monotonic() + 18
        while time.monotonic() < deadline and not self._is_contrato_basico_page():
            if self._is_finalizar_contrato_page():
                return
            wait_small(self.page, 500)
        if not self._is_contrato_basico_page():
            debug = save_debug(self.page, "dados_basicos_contrato_nao_abriu")
            raise RuntimeError(
                "Após salvar atividades/descrição, a subetapa de Número/Datas/Valor não abriu. "
                f"debug={debug}; controles={self._visible_controls_snapshot(80)}"
            )
        self._fill_dados_contrato_basico(form)
        # Preenche valor de honorários e não interage com a justificativa.
        # A declaração de tempestividade RRT NORMAL continua sendo tentada, mas não
        # deve abortar antes de salvar, pois o portal pode renderizá-la somente após validar as datas.
        ensure_previsao_termino_strong(self.page, form.previsao_termino, required=False)
        set_valor_zero_e_doacao(self.page, valor=form.valor_honorarios or "130,68", required=True)
        self._turn_on_rrt_normal_tempestividade(required=False)
        self._anexar_comprovante_extemporaneo(form)
        self._click_salvar_avancar(required=True)
        self._confirmar_rrt_extemporaneo(required=True)
        wait_until_not_busy(self.page, 22000)
        wait_small(self.page, STEP_WAIT_MS)
        if has_visible_required_errors(self.page) or self._is_contrato_basico_page():
            # Alguns campos mascarados só aceitam valor depois da primeira validação,
            # e alguns selects usam option diferente do texto do modelo. Reaplica e salva.
            logger.info("Dados do Contrato ainda não avançaram; reaplicando número/datas, valor e declarações.")
            self._fill_dados_contrato_basico(form)
            ensure_previsao_termino_strong(self.page, form.previsao_termino, required=False)
            set_valor_zero_e_doacao(self.page, valor=form.valor_honorarios or "130,68", required=True)
            self._turn_on_rrt_normal_tempestividade(required=False)
            self._anexar_comprovante_extemporaneo(form)
            self._click_salvar_avancar(required=True)
            self._confirmar_rrt_extemporaneo(required=True)
            wait_until_not_busy(self.page, 22000)
            wait_small(self.page, STEP_WAIT_MS)
        self._turn_on_declaracao_final_responsabilidade(required=False)
        wait_small(self.page, 600)
        # Não deixe o fluxo de autenticação rodar enquanto a tela ainda for
        # "Dados do Contrato". Em particular, isto evita que uma confirmação
        # extemporânea pendente seja confundida com a declaração final.
        deadline = time.monotonic() + 18000 / 1000
        while time.monotonic() < deadline:
            if self._is_finalizar_contrato_page():
                return
            wait_small(self.page, 450)
        debug = save_debug(self.page, "dados_contrato_nao_avancou_apos_extemporaneo")
        raise RuntimeError(
            "O SICCAU permaneceu em Dados do Contrato depois de confirmar a RRT "
            f"extemporanea; nao vou tentar concluir a RRT nesta tela. debug={debug}"
        )
    # ------------------------------------------------------------------
    # Etapa contrato / atividades
    # ------------------------------------------------------------------
    def etapa_contrato_detalhes(self, form: RRTForm, fluxo: str) -> None:
        self._check_deadline("contrato")
        self._session_watchdog()
        logger.info("Etapa dados do contrato/atividades (%s)", fluxo)
        wait_until_not_busy(self.page, 10000)
        wait_small(self.page, 900)
        if self._is_finalizar_contrato_page():
            logger.info("Portal já está na etapa Finalizar Contrato; pulando Dados do Contrato.")
            return
        if not self._is_contrato_page():
            step = self._wait_for_step(["contrato"], timeout_ms=12000)
            if step != "contrato":
                debug = save_debug(self.page, "dados_contrato_nao_encontrado")
                raise RuntimeError(
                    "A tela de Dados do Contrato/Atividades não apareceu. "
                    f"Etapa detectada: {step}; debug={debug}; controles={self._visible_controls_snapshot(60)}"
                )
        # O portal pode reabrir um rascunho diretamente na subetapa final
        # (Número/Data/Valor), sem mostrar endereço e atividades. Aceita esse estado
        # e continua de onde parou, em vez de abortar como tela desconhecida.
        if self._is_contrato_basico_page() and not self._is_contrato_obra_atividades_page():
            logger.info("Portal já está na subetapa final de Dados do Contrato; preenchendo diretamente.")
            self._preencher_salvar_contrato_basico(form)
            return
        # Se o endereço da obra ainda não carregou, aguarda explicitamente.
        deadline = time.monotonic() + 20
        while time.monotonic() < deadline:
            self._check_deadline("aguarda dados do contrato")
            if first_visible(self.page, ['input#cep0', 'input[ng-reflect-name^="cep"]'], timeout=800):
                break
            if self._is_contrato_basico_page() and not self._is_contrato_obra_atividades_page():
                logger.info("Rascunho entrou direto nos dados básicos do contrato.")
                self._preencher_salvar_contrato_basico(form)
                return
            wait_small(self.page, 400)
        self._fill_obra_endereco(form)
        if fluxo == "projeto":
            self._vincular_atividades("Projeto", form.projeto_atividades)
        elif fluxo == "execucao":
            self._vincular_atividades("Execução", form.execucao_atividades)
        elif fluxo == "minimo":
            if form.projeto:
                self._vincular_atividades("Projeto", form.projeto_atividades)
            if form.execucao:
                self._vincular_atividades("Execução", form.execucao_atividades)
        # Tipologia — ID confirmado no HTML: select#tipologia0
        select_first(self.page, ['select#tipologia0', 'select[ng-reflect-name^="tipologia"]'],
                     form.tipologia, required=False)
        # Descrição do serviço
        if not self._set_descricao(form.descricao_servico):
            fill_by_label(self.page, ["Descrição", "Descricao"], form.descricao_servico, required=False)
        # Declaração de Acessibilidade — IDs confirmados: declaracao_acessibilidade00 / 01
        idx = 0 if form.declaracao_acessibilidade in {"atende", "sim", "primeira", "opcao1"} else 1
        self._turn_on_switch('ui-switch[id^="declaracao_acessibilidade"]', index=idx, required=False)
        self._click_salvar_avancar(required=True)
        wait_until_not_busy(self.page, 18000)
        wait_small(self.page, STEP_WAIT_MS)
        if not self._is_contrato_basico_page() and has_visible_required_errors(self.page):
            logger.info("Tela de atividades ainda com validação; reaplicando descrição/acessibilidade e salvando novamente.")
            if form.descricao_servico and not self._set_descricao(form.descricao_servico):
                fill_by_label(self.page, ["Descrição", "Descricao"], form.descricao_servico, required=False)
            self._turn_on_switch('ui-switch[id^="declaracao_acessibilidade"]', index=idx, required=False)
            self._click_salvar_avancar(required=True)
            wait_until_not_busy(self.page, 18000)
            wait_small(self.page, STEP_WAIT_MS)
        # --- Aba de dados do contrato (número, datas, valor) ---
        self._preencher_salvar_contrato_basico(form)
    def _click_concluir_cadastro_rrt(self, required: bool = True) -> bool:
        """Clica no botão final "Concluir Cadastro RRT" de forma robusta.
        Na tela final, o botão pode não ser localizado pelo role do Playwright
        por causa do template Angular. Por isso usamos também seletores por
        texto/title e um fallback por JavaScript dentro da área principal.
        """
        wait_until_not_busy(self.page, 8000)
        wait_small(self.page, 500)
        patterns = [
            re.compile(r"^\s*Concluir\s+Cadastro\s+RRT\s*$", re.I),
            re.compile(r"Concluir\s+Cadastro", re.I),
        ]
        for pat in patterns:
            for role in ("button", "link"):
                try:
                    btn = self.page.get_by_role(role, name=pat).first
                    btn.wait_for(state="visible", timeout=3000)
                    try:
                        btn.scroll_into_view_if_needed(timeout=2000)
                    except Exception:
                        pass
                    try:
                        btn.click(timeout=3000)
                    except Exception:
                        btn.click(timeout=3000, force=True)
                    wait_small(self.page, 900)
                    return True
                except Exception:
                    pass
        for sel in [
            'button:has-text("Concluir Cadastro RRT")',
            'button:has-text("Concluir Cadastro")',
            'a:has-text("Concluir Cadastro RRT")',
            'a:has-text("Concluir Cadastro")',
            'button[title*="concluir" i]',
            '[title*="concluir o cadastro" i]',
        ]:
            try:
                loc = self.page.locator(sel).first
                loc.wait_for(state="visible", timeout=2500)
                try:
                    loc.scroll_into_view_if_needed(timeout=2000)
                except Exception:
                    pass
                try:
                    loc.click(timeout=2500)
                except Exception:
                    loc.click(timeout=2500, force=True)
                wait_small(self.page, 900)
                return True
            except Exception:
                pass
        try:
            clicked = bool(self.page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const els = Array.from(document.querySelectorAll('button,a,[role="button"],[title]')).filter(visible);
                  let candidates = els
                    .map(el => ({
                      el,
                      text: norm(el.innerText || el.textContent || el.value || el.title || el.getAttribute('aria-label') || '')
                    }))
                    .filter(x => x.text.includes('concluir cadastro'));
                  if (!candidates.length) return false;
                  // Preferir o botão da área principal, à direita/embaixo, e não o menu.
                  candidates.sort((a,b) => {
                    const ar = a.el.getBoundingClientRect(), br = b.el.getBoundingClientRect();
                    return (br.left + br.top) - (ar.left + ar.top);
                  });
                  const el = candidates[0].el;
                  el.scrollIntoView({block:'center', inline:'center'});
                  ['mouseover','mousedown','mouseup','click'].forEach(type =>
                    el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window}))
                  );
                  return true;
                }
            """))
            if clicked:
                wait_small(self.page, 900)
                return True
        except Exception:
            pass
        if required:
            debug = save_debug(self.page, "concluir_cadastro_nao_clicado")
            raise RuntimeError(f"Não consegui clicar em 'Concluir Cadastro RRT'; debug={debug}; controles={self._visible_controls_snapshot(80)}")
        return False
    # ------------------------------------------------------------------
    # Autenticar e concluir
    # ------------------------------------------------------------------
    def autenticar_e_concluir(self, cpf: str, senha: str) -> None:
        self._check_deadline("concluir")
        self._session_watchdog()
        # Antes de concluir, o portal exige a confirmação final "Declaro...".
        # Ela não tem id estável, então marcamos por proximidade visual com o texto.
        self._confirmar_rrt_extemporaneo(required=True)
        self._turn_on_declaracao_final_responsabilidade(required=True)
        self._submission_started = True
        self._click_concluir_cadastro_rrt(required=True)
        # Alguns cliques do Angular apenas focam/validam o formulário. Se a tela
        # final continuar visível e o botão ainda existir, clica novamente uma vez.
        try:
            if self.page.locator('button:has-text("Concluir Cadastro")').first.is_visible(timeout=2500):
                self._click_concluir_cadastro_rrt(required=False)
        except Exception:
            pass
        wait_small(self.page, 1200)
        fill_first_verified(self.page, [
            'input#inputCpfCnpj', 'input[name="cpfCnpj"]', 'input[placeholder*="CPF" i]',
            'input#inputCpf', 'input[id*="cpf" i]', 'input[name*="cpf" i]',
            'input[id*="usuario" i]', 'input[name*="usuario" i]',
            'input[id*="login" i]',  'input[name*="login" i]',
            'input[type="text"]',
        ], cpf, required=False, field_name="CPF/CNPJ")
        fill_first_verified(self.page, [
            'input#inputSenha', 'input[name="senha"]', 'input[id*="senha" i]', 'input[name*="senha" i]',
            'input[type="password"]',
        ], senha, required=False, field_name="senha")
        click_button_like(self.page, ["Confirmar"], required=False)
        try:
            self.page.wait_for_load_state("networkidle", timeout=NAV_TIMEOUT_MS)
        except Exception:
            pass
        wait_small(self.page, 800)
    # ------------------------------------------------------------------
    # Boleto
    # ------------------------------------------------------------------
    def _save_download(self, download: Download, fallback: str) -> str:
        dest = unique_path(OUT_DIR / sanitize_filename(download.suggested_filename or fallback))
        download.save_as(str(dest))
        return str(dest)
    def _resolver_modal_escolher_sacado(self, required: bool = False) -> bool:
        """Seleciona a DOC no modal Escolher Sacado e clica no Gerar Boleto do modal."""
        page = self.page
        deadline = time.monotonic() + 8
        has_modal = False
        while time.monotonic() < deadline:
            try:
                body = normalize_cmp(page.locator("body").inner_text(timeout=1000))
                if "escolher sacado" in body:
                    has_modal = True
                    break
            except Exception:
                pass
            wait_small(page, 300)
        if not has_modal:
            return False
        try:
            selected = bool(page.evaluate(
                r"""
                terms => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const clickEl = el => {
                    if (!el) return false;
                    el.scrollIntoView({block:'center', inline:'center'});
                    if (el.matches && el.matches('input[type="checkbox"],input[type="radio"]')) {
                      el.checked = true;
                      el.dispatchEvent(new Event('input', {bubbles:true}));
                      el.dispatchEvent(new Event('change', {bubbles:true}));
                    }
                    const r = el.getBoundingClientRect();
                    const cx = r.left + r.width / 2;
                    const cy = r.top + r.height / 2;
                    ['mouseover','mousemove','mousedown','mouseup','click'].forEach(type =>
                      el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window, clientX:cx, clientY:cy}))
                    );
                    if (typeof el.click === 'function') el.click();
                    return true;
                  };
                  const wanted = terms.map(norm).filter(Boolean);
                  const matchesDoc = text => wanted.every(t => norm(text).includes(t));
                  const roots = Array.from(document.querySelectorAll('.modal,.modal-dialog,.modal-content,[role="dialog"]')).filter(visible);
                  roots.push(document.body);
                  const modal = roots.find(root => norm(root.innerText || '').includes('escolher sacado'));
                  if (!modal) return false;
                  const textEls = Array.from(modal.querySelectorAll('label,div,span,p,strong,b,td,li'))
                    .filter(visible)
                    .filter(el => matchesDoc(el.innerText || el.textContent || ''))
                    .sort((a, b) => {
                      const ar = a.getBoundingClientRect();
                      const br = b.getBoundingClientRect();
                      return (ar.width * ar.height) - (br.width * br.height);
                    });
                  if (!textEls.length) return false;
                  const target = textEls[0];
                  const tr = target.getBoundingClientRect();
                  const row = target.closest('label,.row,.form-check,.custom-control,tr,li,div') || target.parentElement || modal;
                  let controls = Array.from(row.querySelectorAll('input[type="checkbox"],input[type="radio"],button,[role="checkbox"],[role="radio"],span.switch,.custom-control-input,.form-check-input,ui-switch'))
                    .filter(visible);
                  if (!controls.length) {
                    controls = Array.from(modal.querySelectorAll('input[type="checkbox"],input[type="radio"],button,[role="checkbox"],[role="radio"],span.switch,.custom-control-input,.form-check-input,ui-switch'))
                      .filter(visible)
                      .map(el => ({el, r: el.getBoundingClientRect()}))
                      .filter(x => Math.abs(((x.r.top + x.r.bottom) / 2) - ((tr.top + tr.bottom) / 2)) < 90)
                      .sort((a, b) => Math.abs(a.r.left - tr.left) - Math.abs(b.r.left - tr.left))
                      .map(x => x.el);
                  }
                  if (!controls.length) return false;
                  return clickEl(controls[0]);
                }
                """,
                DEFAULT_EMPRESA_CONTRATADA_TERMS,
            ))
        except Exception as exc:
            logger.info("Falha ao selecionar o sacado configurado: %s", exc)
            selected = False
        if not selected:
            if required:
                debug = save_debug(page, "sacado_doc_nao_selecionado")
                raise RuntimeError(f"Nao consegui selecionar a empresa configurada no modal Escolher Sacado. debug={debug}")
            return False
        wait_small(page, 500)
        try:
            clicked = bool(page.evaluate(
                r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const clickEl = el => {
                    el.scrollIntoView({block:'center', inline:'center'});
                    const r = el.getBoundingClientRect();
                    const cx = r.left + r.width / 2;
                    const cy = r.top + r.height / 2;
                    ['mouseover','mousemove','mousedown','mouseup','click'].forEach(type =>
                      el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window, clientX:cx, clientY:cy}))
                    );
                    if (typeof el.click === 'function') el.click();
                    return true;
                  };
                  const roots = Array.from(document.querySelectorAll('.modal,.modal-dialog,.modal-content,[role="dialog"]')).filter(visible);
                  roots.push(document.body);
                  const modal = roots.find(root => norm(root.innerText || '').includes('escolher sacado'));
                  if (!modal) return false;
                  const candidates = Array.from(modal.querySelectorAll('button,a,input,[role="button"],.btn'))
                    .filter(visible)
                    .map(el => ({
                      el,
                      txt: norm([el.innerText, el.textContent, el.value, el.title, el.getAttribute('aria-label')].join(' ')),
                      r: el.getBoundingClientRect()
                    }))
                    .filter(x => x.txt.includes('gerar boleto'))
                    .sort((a, b) => (b.r.top - a.r.top) || (a.r.left - b.r.left));
                  if (!candidates.length) return false;
                  return clickEl(candidates[0].el);
                }
                """
            ))
            if clicked:
                logger.info("Sacado DOC selecionado e Gerar Boleto do modal clicado.")
                wait_small(page, 900)
                return True
        except Exception as exc:
            logger.info("Falha ao clicar em Gerar Boleto no modal de sacado: %s", exc)
        if required:
            debug = save_debug(page, "gerar_boleto_sacado_nao_clicado")
            raise RuntimeError(f"Nao consegui clicar em Gerar Boleto no modal Escolher Sacado. debug={debug}")
        return False

    def _expandir_secao_boletos(self) -> bool:
        """Open the interactive Boleto row, not just its blue section heading."""
        try:
            opened = bool(self.page.evaluate(
                r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const style = window.getComputedStyle(el);
                    const rect = el.getBoundingClientRect();
                    return style.display !== 'none' && style.visibility !== 'hidden'
                      && rect.width > 0 && rect.height > 0;
                  };
                  const click = el => {
                    if (!el) return false;
                    el.scrollIntoView({block: 'center', inline: 'center'});
                    const rect = el.getBoundingClientRect();
                    const x = rect.left + rect.width / 2;
                    const y = rect.top + rect.height / 2;
                    ['mouseover', 'mousemove', 'mousedown', 'mouseup', 'click'].forEach(type =>
                      el.dispatchEvent(new MouseEvent(type, {bubbles: true, cancelable: true, view: window, clientX: x, clientY: y}))
                    );
                    if (typeof el.click === 'function') el.click();
                    return true;
                  };
                  const main = document.querySelector('main') || document.querySelector('router-outlet')?.parentElement || document.body;
                  const body = norm(main.innerText || main.textContent || '');
                  if (body.includes('imprimir boleto') || body.includes('gerar boleto')) return false;
                  const actionableFor = el => {
                    let current = el;
                    while (current && current !== main) {
                      if (current.matches && current.matches(
                        'button,a,[role="button"],[aria-expanded],summary,[data-toggle="collapse"],.mat-expansion-panel-header,.accordion-header,.panel-heading,.card-header'
                      )) return current;
                      current = current.parentElement;
                    }
                    return el;
                  };
                  const nodes = Array.from(main.querySelectorAll(
                    'button,a,[role="button"],[aria-expanded],summary,[data-toggle="collapse"],.mat-expansion-panel-header,.accordion-header,.panel-heading,.card-header,div,span'
                  ))
                    .filter(visible)
                    .map(el => {
                      const target = actionableFor(el);
                      return {
                        el: target,
                        text: norm(el.innerText || el.textContent || el.getAttribute('aria-label') || ''),
                        rect: target.getBoundingClientRect(),
                        expanded: target.getAttribute('aria-expanded')
                      };
                    })
                    .filter(item => item.text === 'boletos' || item.text === 'boleto');
                  const unique = [];
                  for (const item of nodes) {
                    if (!unique.some(existing => existing.el === item.el)) unique.push(item);
                  }
                  unique.sort((a, b) => {
                    const aClosed = a.expanded === 'false' ? 0 : 1;
                    const bClosed = b.expanded === 'false' ? 0 : 1;
                    return aClosed - bClosed
                      || (b.rect.top - a.rect.top)
                      || (a.rect.width * a.rect.height - b.rect.width * b.rect.height);
                  });
                  for (const item of unique) {
                    if (visible(item.el) && click(item.el)) return true;
                  }
                  return false;
                }
                """
            ))
            if opened:
                logger.info("Secao Boletos expandida para localizar a acao de gerar/imprimir boleto.")
                wait_small(self.page, 600)
            return opened
        except Exception as exc:
            logger.info("Falha ao expandir secao Boletos: %s", exc)
            return False

    def _click_imprimir_boleto_robusto(self, required: bool = True) -> bool:
        """Clica especificamente no botão final "Imprimir Boleto" da tela Visualizar RRT.
        O SICCAU às vezes renderiza esse botão sem nome acessível estável; em outras
        vezes o texto fica em tooltip/atributos Angular. Por isso esta rotina limita a
        busca à área principal da tela e usa vários níveis de fallback antes de desistir.
        """
        page = self.page
        def after_boleto_click(source: str) -> bool:
            logger.info("Clique em boleto por %s", source)
            wait_small(page, 500)
            self._resolver_modal_escolher_sacado(required=False)
            return True
        try:
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            wait_small(page, 250)
        except Exception:
            pass
        self._expandir_secao_boletos()
        patterns = [
            re.compile(r"^\s*Imprimir\s+Boleto\s*$", re.I),
            re.compile(r"Imprimir\s+Boleto", re.I),
            re.compile(r"^\s*Gerar\s+Boleto\s*$", re.I),
            re.compile(r"Gerar\s+Boleto", re.I),
        ]
        # 1) Nome acessível / texto visível.
        for pat in patterns:
            for role in ("button", "link"):
                try:
                    loc = page.get_by_role(role, name=pat).first
                    loc.wait_for(state="visible", timeout=2500)
                    try:
                        loc.scroll_into_view_if_needed(timeout=2000)
                    except Exception:
                        pass
                    try:
                        loc.click(timeout=3500)
                    except Exception:
                        loc.click(timeout=3500, force=True)
                    return after_boleto_click(f"role={role}")
                except Exception:
                    pass
            try:
                loc = page.get_by_text(pat).first
                loc.wait_for(state="visible", timeout=2500)
                try:
                    loc.scroll_into_view_if_needed(timeout=2000)
                except Exception:
                    pass
                # Clica no ancestral acionável quando o texto está dentro de span/i.
                try:
                    loc.locator("xpath=ancestor-or-self::button[1] | xpath=ancestor-or-self::a[1]").first.click(timeout=2500)
                except Exception:
                    loc.click(timeout=3500, force=True)
                return after_boleto_click("texto visivel")
            except Exception:
                pass
        # 2) Atributos comuns no SICCAU/Bootstrap/Angular.
        selectors = [
            'main button[title*="Boleto" i]',
            'main a[title*="Boleto" i]',
            'main [role="button"][title*="Boleto" i]',
            'main button[aria-label*="Boleto" i]',
            'main a[aria-label*="Boleto" i]',
            'main [ng-reflect-tooltip*="Boleto" i]',
            'main [ng-reflect-title*="Boleto" i]',
            'main [data-original-title*="Boleto" i]',
            'main [tooltip*="Boleto" i]',
        ]
        for sel in selectors:
            try:
                loc = page.locator(sel).first
                loc.wait_for(state="visible", timeout=2000)
                try:
                    loc.scroll_into_view_if_needed(timeout=1500)
                except Exception:
                    pass
                try:
                    loc.click(timeout=3000)
                except Exception:
                    loc.click(timeout=3000, force=True)
                return after_boleto_click(f"seletor={sel}")
            except Exception:
                pass
        # 3) Fallback DOM: varre texto + atributos, ignora o menu lateral e clica no
        # botão/link acionável mais próximo. Primeiro exige "imprimir boleto"; depois,
        # na tela Visualizar RRT, aceita o primeiro botão de ação inferior com "boleto".
        try:
            clicked = bool(page.evaluate(r"""
                () => {
                  const norm = s => String(s || '')
                    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
                    .replace(/\s+/g, ' ').trim().toLowerCase();
                  const visible = el => {
                    if (!el) return false;
                    const st = window.getComputedStyle(el);
                    const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const label = el => {
                    const attrs = Array.from(el.attributes || []).map(a => `${a.name}=${a.value}`).join(' ');
                    return norm([el.innerText, el.textContent, el.value, el.title, el.getAttribute('aria-label'), attrs].join(' '));
                  };
                  const actionable = el => el.closest('button,a,[role="button"],input,.btn') || el;
                  const main = document.querySelector('main') || document.querySelector('router-outlet')?.parentElement || document.body;
                  const raw = Array.from(main.querySelectorAll('button,a,input,[role="button"],.btn,[title],[aria-label],[ng-reflect-tooltip],[data-original-title],span,i'))
                    .filter(visible)
                    .map(el => {
                      const clickEl = actionable(el);
                      const txt = label(el) + ' ' + label(clickEl);
                      const r = clickEl.getBoundingClientRect();
                      return {el, clickEl, txt, y: r.top, x: r.left, area: r.width * r.height};
                    })
                    .filter(x => visible(x.clickEl));
                  let candidates = raw.filter(x => x.txt.includes('imprimir boleto'));
                  if (!candidates.length) {
                    const bodyText = norm(document.body.innerText || document.body.textContent || '');
                    if (bodyText.includes('visualizar rrt') || bodyText.includes('rrt minimo: nao registrado') || bodyText.includes('rrt minimo: não registrado')) {
                      candidates = raw.filter(x => x.txt.includes('boleto') && (x.txt.includes('imprimir') || x.y > window.innerHeight * 0.55));
                    }
                  }
                  candidates.sort((a,b) => (b.y - a.y) || (a.x - b.x));
                  for (const item of candidates) {
                    const el = item.clickEl;
                    el.scrollIntoView({block:'center', inline:'center'});
                    const r = el.getBoundingClientRect();
                    const cx = r.left + r.width / 2;
                    const cy = r.top + r.height / 2;
                    ['mouseover','mousemove','mousedown','mouseup','click'].forEach(type =>
                      el.dispatchEvent(new MouseEvent(type, {bubbles:true, cancelable:true, view:window, clientX:cx, clientY:cy}))
                    );
                    if (typeof el.click === 'function') el.click();
                    return true;
                  }
                  return false;
                }
            """))
            if clicked:
                return after_boleto_click("fallback DOM")
        except Exception:
            pass
        # 4) Último fallback: clica por coordenada no primeiro botão inferior que contenha boleto.
        try:
            box = page.evaluate(r"""
                () => {
                  const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/\s+/g,' ').trim().toLowerCase();
                  const visible = el => {
                    const st = window.getComputedStyle(el); const r = el.getBoundingClientRect();
                    return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
                  };
                  const main = document.querySelector('main') || document.body;
                  const els = Array.from(main.querySelectorAll('button,a,.btn,[role="button"]')).filter(visible)
                    .map(el => ({el, txt:norm([el.innerText, el.textContent, el.value, el.title, el.getAttribute('aria-label'), Array.from(el.attributes||[]).map(a=>a.value).join(' ')].join(' ')), r:el.getBoundingClientRect()}))
                    .filter(x => x.txt.includes('boleto'))
                    .sort((a,b) => (b.r.top - a.r.top) || (a.r.left - b.r.left));
                  if (!els.length) return null;
                  const r = els[0].r;
                  return {x:r.left + r.width/2, y:r.top + r.height/2};
                }
            """)
            if box:
                page.mouse.click(float(box['x']), float(box['y']))
                return after_boleto_click("coordenada")
        except Exception:
            pass
        if required:
            raise RuntimeError("Botão/link não encontrado: Imprimir Boleto")
        return False
    def gerar_boleto(self, label: str) -> BoletoResult:
        result = BoletoResult()
        page = self.page
        wait_until_not_busy(page, 2500)
        wait_small(page, 800)
        try:
            parsed = extract_barcode_like(page.content())
            result.linha_digitavel = parsed["linha_digitavel"]
            result.codigo_barras   = parsed["codigo_barras"]
        except Exception:
            pass
        # Na tela "Visualizar RRT", depois de concluir o cadastro, o boleto fica
        # disponível no botão "Imprimir Boleto".
        #
        # REGRA V13: nunca mais transformar a tela/visualizador do Chrome em PDF.
        # O arquivo do boleto só é aceito quando vier de download real, resposta
        # HTTP com Content-Type application/pdf ou URL/endereço que entregue bytes
        # de PDF verdadeiro. PDFs gerados por page.pdf() viravam um print torto do
        # visualizador e não devem ser considerados boleto.
        pdf_responses = []
        seen_response_keys = set()
        failed_response_keys = set()
        boleto_metadata_responses = []
        seen_metadata_keys = set()
        boleto_deadline = time.monotonic() + 120
        def _response_is_pdf_like(resp) -> bool:
            try:
                headers = {str(k).lower(): str(v) for k, v in (resp.headers or {}).items()}
                ctype = headers.get("content-type", "").lower()
                disp = headers.get("content-disposition", "").lower()
                url = (resp.url or "").lower()
                return (
                    "application/pdf" in ctype
                    or ("pdf" in ctype and "html" not in ctype)
                    or (".pdf" in url and "html" not in ctype)
                    or ("rpt.imprime" in url and ("boleto" in url or "pdf" in ctype or "attachment" in disp))
                    or ("boleto" in url and ("pdf" in ctype or "attachment" in disp))
                )
            except Exception:
                return False
        def _response_is_boleto_metadata(resp) -> bool:
            """Keep SICCAU boleto responses even when they are JSON/octet-stream.

            The portal does not consistently expose the RRT number on the page after
            "Escolher Sacado". Some deployments return it in the boleto endpoint
            before the PDF is made available, so this response is the authoritative
            source for the number while PDF acceptance stays strict below.
            """
            try:
                url = (resp.url or "").lower()
                method = str(getattr(resp.request, "method", "")).upper()
                return (
                    "boleto" in url
                    or "sacado" in url
                    or ("financeiro" in url and method in {"POST", "PUT", "PATCH"})
                )
            except Exception:
                return False

        def _track_pdf_response(resp) -> None:
            try:
                is_pdf_like = _response_is_pdf_like(resp)
                is_boleto_metadata = _response_is_boleto_metadata(resp)
                if not (is_pdf_like or is_boleto_metadata):
                    return
                key = (resp.url or "") + "|" + str(resp.status)
                if key not in seen_response_keys:
                    seen_response_keys.add(key)
                    pdf_responses.append(resp)
                    logger.info("Resposta candidata a boleto capturada: %s", resp.url)
                if is_boleto_metadata and key not in seen_metadata_keys:
                    seen_metadata_keys.add(key)
                    boleto_metadata_responses.append(resp)
            except Exception:
                pass
        def _register_page_for_pdf_capture(pg: Page) -> None:
            try:
                pg.on("response", _track_pdf_response)
            except Exception:
                pass
        try:
            for pg in list(self.context.pages):
                _register_page_for_pdf_capture(pg)
            self.context.on("page", _register_page_for_pdf_capture)
        except Exception:
            pass
        def _save_pdf_bytes(data: bytes, source_name: str) -> bool:
            try:
                if not data:
                    return False
                trimmed = data[:4096].lstrip()
                # PDF real começa com %PDF. Mantemos um fallback por tamanho apenas
                # quando o response já veio rotulado como application/pdf, mas nunca
                # aceitamos HTML/print de página.
                if not trimmed.startswith(b"%PDF"):
                    return False
                p = unique_path(OUT_DIR / f"{sanitize_filename(label)}_boleto_real_{time.strftime('%Y%m%d_%H%M%S')}.pdf")
                p.write_bytes(data)
                result.pdf_path = str(p)
                logger.info("Boleto PDF real salvo de %s em %s", source_name, p)
                return True
            except Exception as e:
                logger.info("Falha ao salvar PDF real de %s: %s", source_name, e)
                return False
        def _save_captured_pdf_response() -> bool:
            for resp in list(pdf_responses):
                try:
                    key = (getattr(resp, 'url', '') or '') + "|" + str(getattr(resp, 'status', ''))
                    if key in failed_response_keys:
                        continue
                    body = resp.body()
                    if _save_pdf_bytes(body, resp.url):
                        return True
                    failed_response_keys.add(key)
                except Exception as e:
                    key = (getattr(resp, 'url', '') or '') + "|" + str(getattr(resp, 'status', ''))
                    failed_response_keys.add(key)
                    logger.info("Resposta candidata não pôde ser lida como PDF: %s | %s", getattr(resp, 'url', ''), e)
            return False
        def _extract_rrt_number_from_boleto_payload(payload: object) -> str:
            """Read only explicit RRT fields from a SICCAU boleto payload."""
            def from_value(value: object) -> str:
                candidate = normalize_spaces(str(value or ""))
                digits = re.sub(r"\D+", "", candidate)
                if 6 <= len(digits) <= 20:
                    return candidate
                return ""

            def visit(value: object) -> str:
                if isinstance(value, Mapping):
                    for key, item in value.items():
                        key_cmp = normalize_cmp(str(key))
                        if "rrt" in key_cmp or "registro" in key_cmp:
                            found = from_value(item)
                            if found:
                                return found
                        found = visit(item)
                        if found:
                            return found
                elif isinstance(value, list):
                    for item in value:
                        found = visit(item)
                        if found:
                            return found
                elif isinstance(value, str):
                    return extract_rrt_number(value)
                return ""

            return visit(payload)

        def _capture_boleto_metadata() -> bool:
            """Extract number and barcode from non-PDF boleto endpoint responses."""
            captured = False
            for resp in list(boleto_metadata_responses):
                try:
                    raw = resp.body()
                    if not raw:
                        continue
                    if _save_pdf_bytes(raw, resp.url):
                        captured = True
                    text = raw.decode("utf-8", errors="ignore")
                    parsed = extract_barcode_like(text)
                    result.linha_digitavel = result.linha_digitavel or parsed["linha_digitavel"]
                    result.codigo_barras = result.codigo_barras or parsed["codigo_barras"]
                    if not result.numero_rrt:
                        try:
                            payload = json.loads(text)
                        except Exception:
                            payload = text
                        result.numero_rrt = _extract_rrt_number_from_boleto_payload(payload)
                    # Alguns ambientes devolvem JSON com o link autenticado do
                    # boleto em vez de disparar um download no navegador.
                    for found_url in re.findall(
                        r"(?:https?://|/)[^\"'\s\\]+(?:boleto|pdf|imprime)[^\"'\s\\]*",
                        text,
                        flags=re.I,
                    ):
                        candidate_url = urljoin(resp.url, found_url.replace("\\/", "/"))
                        if _download_pdf_from_url(candidate_url):
                            captured = True
                            break
                    captured = captured or bool(
                        result.numero_rrt or result.linha_digitavel or result.codigo_barras
                    )
                except Exception as exc:
                    logger.info("Falha ao ler metadados de boleto: %s", exc)
            if result.numero_rrt:
                logger.info("Numero da RRT capturado na resposta de boleto: %s", result.numero_rrt)
            return captured

        def _download_pdf_from_url(url: str) -> bool:
            try:
                if not url or not str(url).lower().startswith(("http://", "https://")):
                    return False
                low = url.lower()
                if not any(k in low for k in ["boleto", "rpt.imprime", "pdf", "financeiro"]):
                    return False
                resp = self.context.request.get(url, timeout=20000)
                headers = {str(k).lower(): str(v) for k, v in (resp.headers or {}).items()}
                ctype = headers.get("content-type", "").lower()
                body = resp.body()
                if body and (body[:4096].lstrip().startswith(b"%PDF") or "application/pdf" in ctype):
                    return _save_pdf_bytes(body, url)
            except Exception as e:
                logger.info("Falha ao baixar PDF real pela URL %s: %s", url, e)
            return False
        def _capturar_de_pagina(pg: Page) -> bool:
            try:
                _register_page_for_pdf_capture(pg)
                try:
                    pg.wait_for_load_state("domcontentloaded", timeout=15000)
                except Exception:
                    pass
                wait_small(pg, 1500)
                if _save_captured_pdf_response():
                    return True
                if _download_pdf_from_url(pg.url or ""):
                    return True
                try:
                    embedded_sources = pg.evaluate(
                        """() => Array.from(document.querySelectorAll('iframe[src],embed[src],object[data]'))
                          .map(el => el.getAttribute('src') || el.getAttribute('data') || '')
                          .filter(Boolean)"""
                    )
                    for source in embedded_sources or []:
                        if _download_pdf_from_url(str(source)):
                            return True
                except Exception:
                    pass
                parsed = extract_barcode_like(pg.content())
                result.linha_digitavel = result.linha_digitavel or parsed["linha_digitavel"]
                result.codigo_barras   = result.codigo_barras   or parsed["codigo_barras"]
                if result.linha_digitavel or result.codigo_barras:
                    return True
                # Debug apenas em PNG. Não salva page.pdf() para evitar boleto falso.
                title_url = ((pg.url or "") + " " + (pg.title() if hasattr(pg, 'title') else "")).lower()
                if any(k in title_url for k in ["boleto", "financeiro", "pdf", "rpt.imprime"]):
                    try:
                        dbg = unique_path(OUT_DIR / f"{sanitize_filename(label)}_boleto_debug_{time.strftime('%Y%m%d_%H%M%S')}.png")
                        pg.screenshot(path=str(dbg), full_page=True)
                        result.debug_path = str(dbg)
                    except Exception:
                        pass
            except Exception:
                pass
            return False
        def _capturar_abas_abertas() -> bool:
            for candidate in list(self.context.pages):
                if candidate is page:
                    continue
                if _capturar_de_pagina(candidate):
                    return True
            return False
        for attempt in range(2):
            if time.monotonic() > boleto_deadline:
                break
            # Download direto.
            try:
                with page.expect_download(timeout=7000) as dl:
                    self._click_imprimir_boleto_robusto(required=True)
                result.pdf_path = self._save_download(dl.value, f"{label}_boleto.pdf")
                return result
            except Exception as e:
                logger.info("Tentativa %s de download do boleto sem captura direta: %s", attempt + 1, e)
                try:
                    wait_small(page, 1200)
                    _capture_boleto_metadata()
                    if _save_captured_pdf_response():
                        return result
                    if _capturar_abas_abertas():
                        return result
                except Exception:
                    pass
            # Popup vinculado à página.
            try:
                with page.expect_popup(timeout=12000) as pi:
                    self._click_imprimir_boleto_robusto(required=True)
                popup = pi.value
                if _capturar_de_pagina(popup):
                    return result
                try:
                    with popup.expect_download(timeout=10000) as dl:
                        click_button_like(popup, ["Download", "Salvar", "PDF", "Imprimir", "Boleto"], required=False)
                    result.pdf_path = self._save_download(dl.value, f"{label}_boleto.pdf")
                    return result
                except Exception:
                    pass
            except Exception as e:
                logger.info("Tentativa %s de popup do boleto sem captura: %s", attempt + 1, e)
            # Nova aba no contexto, mesmo sem evento de popup direto.
            try:
                with self.context.expect_page(timeout=12000) as pi:
                    self._click_imprimir_boleto_robusto(required=True)
                new_page = pi.value
                if _capturar_de_pagina(new_page):
                    return result
            except Exception as e:
                logger.info("Tentativa %s de nova página do boleto sem captura: %s", attempt + 1, e)
            # Alguns endpoints abrem/atualizam no mesmo frame sem evento de popup.
            try:
                if self._click_imprimir_boleto_robusto(required=False):
                    try:
                        page.wait_for_load_state("networkidle", timeout=10000)
                    except Exception:
                        pass
                    wait_small(page, 1800)
                    _capture_boleto_metadata()
                    if _save_captured_pdf_response():
                        return result
                    parsed = extract_barcode_like(page.content())
                    result.linha_digitavel = result.linha_digitavel or parsed["linha_digitavel"]
                    result.codigo_barras   = result.codigo_barras   or parsed["codigo_barras"]
                    if result.linha_digitavel or result.codigo_barras:
                        return result
                    # Verifica todas as abas abertas após o clique.
                    if _capturar_abas_abertas():
                        return result
            except Exception as e:
                logger.info("Tentativa %s no mesmo frame sem captura: %s", attempt + 1, e)
        # Demais botões genéricos, mantendo compatibilidade com outras telas do CAU.
        if time.monotonic() <= boleto_deadline:
            generic_btn_groups = [["Gerar Boleto"], ["Boleto"], ["PDF"]]
        else:
            generic_btn_groups = []
        for btn_texts in generic_btn_groups:
            try:
                with page.expect_download(timeout=5000) as dl:
                    click_button_like(page, btn_texts, required=False)
                result.pdf_path = self._save_download(dl.value, f"{label}_boleto.pdf")
                return result
            except Exception:
                pass
            try:
                with page.expect_popup(timeout=5000) as pi:
                    click_button_like(page, btn_texts, required=False)
                popup = pi.value
                popup.wait_for_load_state("domcontentloaded", timeout=10000)
                wait_small(popup, 800)
                try:
                    parsed = extract_barcode_like(popup.content())
                    result.linha_digitavel = result.linha_digitavel or parsed["linha_digitavel"]
                    result.codigo_barras   = result.codigo_barras   or parsed["codigo_barras"]
                except Exception:
                    pass
                try:
                    with popup.expect_download(timeout=4000) as dl:
                        click_button_like(popup, ["Download", "Salvar", "PDF"], required=False)
                    result.pdf_path = self._save_download(dl.value, f"{label}_boleto.pdf")
                    return result
                except Exception:
                    pass
            except Exception:
                pass
        # Se chegou à tela de visualização com o botão de boleto, o RRT foi criado,
        # mas o navegador/portal não entregou o PDF automaticamente. Salvamos a
        # tela e sinalizamos isso no resultado, sem fingir que o PDF existe.
        try:
            html = page.content()
            if "Imprimir Boleto" in html and "NÃO REGISTRADO" in html:
                logger.info("RRT criado e boleto disponível no portal, mas o PDF não foi capturado automaticamente.")
        except Exception:
            pass
        # Última chance: alguma resposta PDF pode ter chegado atrasada.
        try:
            if _save_captured_pdf_response():
                return result
            if _capturar_abas_abertas():
                return result
            for pg in list(self.context.pages):
                try:
                    if _download_pdf_from_url(pg.url or ""):
                        return result
                except Exception:
                    pass
        except Exception:
            pass
        # Fallback somente para debug em PNG. Não usar page.pdf(): isso gera
        # impressão torta da página/visualizador, não boleto oficial.
        try:
            p = unique_path(OUT_DIR / f"{sanitize_filename(label)}_tela_{time.strftime('%Y%m%d_%H%M%S')}.png")
            page.screenshot(path=str(p), full_page=True)
            logger.info("Screenshot de debug salvo em %s", p)
            result.debug_path = str(p)
        except Exception as e:
            logger.warning("Erro ao salvar captura de debug: %s", e)
        return result
    # ------------------------------------------------------------------
    # Fluxo completo
    # ------------------------------------------------------------------
    def emitir_fluxo(self, cpf: str, senha: str, form: RRTForm, fluxo: str) -> EmissaoItem:
        self._flow_deadline = time.monotonic() + self.flow_timeout_min * 60
        self._submission_started = False
        started = time.monotonic()
        try:
            self.login(cpf, senha)
            self.open_cadastro("simples" if fluxo in {"projeto", "execucao"} else "minimo")
            step = self._current_step()
            logger.info("Etapa detectada após abrir cadastro: %s | url=%s", step, self.page.url)
            if step == "intro_minimo":
                self._click_avancar_intro_minimo()
                step = self._wait_for_step(["pre_requisito", "contratante", "contrato"], timeout_ms=30000)
                logger.info("Etapa após introdução do RRT Mínimo: %s", step)
            elif step == "intro_simples":
                self._click_avancar_intro_simples()
                step = self._wait_for_step(["pre_requisito", "contratante", "contrato"], timeout_ms=30000)
                logger.info("Etapa após introdução do RRT Simples: %s", step)
            if step == "pre_requisito":
                self.etapa_pre_requisito_participacao(form)
                step = self._current_step()
                logger.info("Etapa após pré-requisito: %s", step)
            if step == "contratante":
                self.etapa_contratante(form)
                step = self._current_step()
                logger.info("Etapa após contratante: %s", step)
            if step != "contrato":
                debug = save_debug(self.page, f"fluxo_{fluxo}_etapa_invalida")
                raise RuntimeError(
                    "Não foi possível chegar à etapa Dados do Contrato/Atividades antes de vincular atividades. "
                    f"Etapa detectada: {step}; debug={debug}; controles={self._visible_controls_snapshot(60)}"
                )
            self.etapa_contrato_detalhes(form, fluxo)
            self.autenticar_e_concluir(cpf, senha)
            try:
                numero_rrt = extract_rrt_number(self.page.locator("body").inner_text(timeout=2500))
            except Exception:
                numero_rrt = ""
            boleto  = self.gerar_boleto(fluxo)
            numero_rrt = numero_rrt or boleto.numero_rrt
            if not numero_rrt:
                try:
                    numero_rrt = extract_rrt_number(self.page.locator("body").inner_text(timeout=2500))
                except Exception:
                    pass
            sucesso = bool(boleto.pdf_path or boleto.linha_digitavel or boleto.codigo_barras)
            return EmissaoItem(
                tipo_fluxo=fluxo,
                sucesso=sucesso,
                mensagem=(
                    f"Fluxo concluído em {int(time.monotonic()-started)}s."
                    if sucesso else
                    "Fluxo executado, mas o boleto não foi localizado automaticamente."
                ),
                boleto_pdf=boleto.pdf_path,
                numero_rrt=numero_rrt,
                submission_started=self._submission_started,
                linha_digitavel=boleto.linha_digitavel,
                codigo_barras=boleto.codigo_barras,
                debug_path=boleto.debug_path,
            )
        except Exception as e:
            debug = save_debug(self.page, f"erro_{fluxo}")
            logger.exception("Falha no fluxo %s", fluxo)
            return EmissaoItem(
                tipo_fluxo=fluxo, sucesso=False,
                mensagem=f"{e} | debug: {debug}",
                submission_started=self._submission_started,
            )
# ---------------------------------------------------------------------------
# Plano de execução e resultado
# ---------------------------------------------------------------------------
def build_execution_plan(form: RRTForm) -> List[str]:
    if form.tipo_rrt == "minimo":
        return ["minimo"]
    plan: List[str] = []
    if form.projeto:
        plan.append("projeto")
    if form.execucao:
        plan.append("execucao")
    return plan
def save_result(input_file: Path, items: List[EmissaoItem], form: RRTForm) -> Path:
    ts = time.strftime("%Y%m%d_%H%M%S")
    out = OUT_DIR / f"resultado_{sanitize_filename(input_file.stem)}_{ts}.json"
    payload = {
        "sucesso": all(i.sucesso for i in items),
        "tipo_rrt": form.tipo_rrt,
        "projeto": form.projeto,
        "execucao": form.execucao,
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
            for i in items
        ],
    }
    out.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return out
def print_plan(form: RRTForm) -> None:
    plan = build_execution_plan(form)
    print(f"TXT validado — tipo_rrt={form.tipo_rrt}")
    print(f"projeto={form.projeto}  execucao={form.execucao}")
    print(f"fluxos: {', '.join(plan)}")
    print(f"ativ. projeto:  {', '.join(a.code for a in form.projeto_atividades) or '(nenhuma)'}")
    print(f"ativ. execução: {', '.join(a.code for a in form.execucao_atividades) or '(nenhuma)'}")
    print(f"descrição: {len(form.descricao_servico)} chars")
# ---------------------------------------------------------------------------
# Notificação local opcional
# ---------------------------------------------------------------------------
def notify_user(title: str, message: str) -> None:
    """Mostra um pop-up simples no Windows ao final da execução.
    Não interfere na automação. Se o ambiente não permitir janela gráfica,
    apenas ignora silenciosamente.
    """
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        messagebox.showinfo(title, message, parent=root)
        root.destroy()
        return
    except Exception:
        pass
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, message, title, 0x40)
    except Exception:
        pass
def atualizar_catalogo_atividades(cpf: str, senha: str, timeout: int = 20, oculto: bool = True) -> Path:
    """Confirma o login e mantém o catálogo local sem iniciar um cadastro de RRT."""
    with sync_playwright() as pw:
        bot = CaurrtBot(pw, headless=False, oculto=oculto, flow_timeout_min=timeout)
        try:
            bot.login(cpf, senha)
            catalog = load_activity_catalog(BASE_DIR)
            catalog["list_source"] = str(catalog.get("list_source") or catalog.get("source") or "catalogo_local")
            catalog["source"] = "portal_login_confirmado_cache_local"
            catalog["verified_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            path = save_activity_catalog(catalog)
            logger.info(
                "Login confirmado sem abrir cadastro de RRT. Catálogo local mantido: %s projeto, %s execução.",
                len(catalog.get("project", [])),
                len(catalog.get("execution", [])),
            )
            return path
        finally:
            bot.close()
# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------
def main() -> int:
    parser = argparse.ArgumentParser(
        description="Automação de emissão de RRT CAU — versão definitiva auditada"
    )
    parser.add_argument("txt", help="Caminho do arquivo TXT de entrada")
    parser.add_argument("--validar", action="store_true",
                        help="Valida o TXT e mostra o plano sem abrir o navegador.")
    parser.add_argument("--headless", action="store_true",
                        help="Executa em headless puro. Use só se o boleto ainda baixar corretamente no seu ambiente.")
    parser.add_argument("--oculto", action="store_true",
                        help="Executa com o Chrome fora da tela, preservando o visualizador de PDF para capturar o boleto real.")
    parser.add_argument("--notify", action="store_true",
                        help="Mostra um pop-up no final informando sucesso ou erro.")
    parser.add_argument("--timeout", type=int, default=DEFAULT_FLOW_TIMEOUT_MIN,
                        help=f"Timeout por fluxo em minutos (padrão: {DEFAULT_FLOW_TIMEOUT_MIN}).")
    args = parser.parse_args()
    txt_path = Path(args.txt).resolve()
    try:
        raw  = parse_txt(txt_path)
        form = build_form(raw)
        print_plan(form)
    except Exception as e:
        logger.exception("Erro ao validar o TXT")
        print(f"Erro no TXT: {e}")
        return 2
    if args.validar:
        return 0
    cpf, senha = read_credentials()
    if not cpf or not senha:
        print("CPF/login e senha são obrigatórios.")
        return 3
    plan    = build_execution_plan(form)
    results: List[EmissaoItem] = []
    with sync_playwright() as pw:
        for fluxo in plan:
            bot = CaurrtBot(pw, headless=args.headless, oculto=args.oculto, flow_timeout_min=args.timeout)
            try:
                results.append(
                    bot.emitir_fluxo(cpf, senha, copy.deepcopy(form), fluxo)
                )
            finally:
                bot.close()
    result_path = save_result(txt_path, results, form)
    print("\n===== RESULTADO =====")
    for item in results:
        print(f"\n[{item.tipo_fluxo.upper()}] {'✓ SUCESSO' if item.sucesso else '✗ ERRO'}")
        print(f"  {item.mensagem}")
        print(f"  PDF:   {item.boleto_pdf or '(não encontrado)'}")
        print(f"  Linha: {item.linha_digitavel or '(não encontrada)'}")
        if item.debug_path:
            print(f"  Debug: {item.debug_path}")
    print(f"\nJSON: {result_path}")
    ok_final = all(i.sucesso for i in results)
    if args.notify:
        if ok_final:
            pdfs = [i.boleto_pdf for i in results if i.boleto_pdf]
            msg = "Automação concluída com sucesso."
            if pdfs:
                msg += "\n\nBoleto salvo em:\n" + "\n".join(pdfs)
            msg += f"\n\nJSON: {result_path}"
            notify_user("RRT concluído", msg)
        else:
            erros = [f"[{i.tipo_fluxo.upper()}] {i.mensagem}" for i in results if not i.sucesso]
            msg = "A automação terminou com erro."
            if erros:
                msg += "\n\n" + "\n".join(erros[:3])
            msg += f"\n\nJSON: {result_path}"
            notify_user("RRT com erro", msg)
    return 0 if ok_final else 1
if __name__ == "__main__":
    raise SystemExit(main())
