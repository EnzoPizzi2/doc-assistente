# -*- coding: utf-8 -*-
"""Desktop interface for the RRT automation."""
from __future__ import annotations

import copy
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from datetime import date, datetime
from pathlib import Path
from tkinter import BOTH, END, LEFT, RIGHT, X, Y, BooleanVar, StringVar, Tk, filedialog, messagebox, simpledialog
import tkinter as tk
from tkinter import ttk
from tkinter.scrolledtext import ScrolledText
from typing import Dict, Iterable, List, Mapping, Optional, Tuple

from activity_catalog import (
    CACHE_PATH as ACTIVITY_CACHE_PATH,
    DEFAULT_UNITS,
    activity_occurrences,
    activity_slot_id,
    activity_slots,
    code_to_key,
    entries_for_prefix,
    load_activity_catalog,
)
from batch_state import BatchItem, add_sources, clear_batch, load_batch, remove_items
from app_runtime import (
    app_base_dir,
    app_browser_dir,
    app_converted_dir,
    app_created_forms_history_dir,
    app_descriptions_dir,
    app_input_dir,
    app_logs_dir,
    app_models_dir,
    app_output_dir,
    app_resource_path,
    app_system_dir,
    app_worker_path,
    runtime_integrity_issues,
)
from backup_state import create_state_backup
from descritivo_generator import (
    DEFAULT_MODEL as DEFAULT_DESCRITIVO_MODEL,
    DescritivoError,
    available_api_key,
    build_prompt as build_descritivo_prompt,
    generate_descritivo,
    write_descritivo_txt,
)
from formulario_creator import create_formulario
from history_store import list_operations, mark_checked
from memorial_ai_generator import (
    DEFAULT_MODEL as DEFAULT_MEMORIAL_AI_MODEL,
    MemorialAiError,
    build_memorial_pdf_only,
    generate_memorial_from_pdfs,
    validate_pdf_attachments,
)
from memorial_spreadsheet_generator import (
    MODEL_2025,
    MODEL_GL,
    PAVILION_MODELS,
    fill_memorial_workbook,
    generate_memorial_spreadsheet_payload,
    memorial_template_path,
    validate_spreadsheet_template,
)
from openai_key_store import (
    KeyStoreError,
    clear_openai_key,
    has_saved_openai_key,
    load_openai_key,
    save_openai_key,
)
from rrt_form_updater import RrtFormUpdateError, fill_description_in_form
from siccau_password_store import (
    PasswordStoreError,
    clear_siccau_password,
    has_saved_siccau_password,
    load_siccau_password,
    save_siccau_password,
)
from rrt_records import parse_record


APP_TITLE = "DOC RRT Assistente"
CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
CONFIG_PATH = CONFIG_DIR / "config.json"
OVERRIDES_PATH = CONFIG_DIR / "activity_overrides_current.json"
CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
KEY_RE = re.compile(r"^([^=#][^=]*?)=(.*)$")
MULTILINE_KEYS = {"descricao_servico"}

DOC_BLUE = "#42a5ee"
DOC_BLUE_DARK = "#12324a"
DOC_GREEN = "#00e82a"
DOC_BG = "#f4f9fd"
DOC_PANEL = "#ffffff"
DOC_LINE = "#d8e7f2"
DOC_MUTED = "#5f7180"
DOC_ERROR = "#b3261e"
DOC_WARN = "#9a6700"
DOC_OK = "#137333"

REQUIRED_LABELS = {
    "tipo_rrt": "Tipo de RRT",
    "forma_participacao": "Forma de participação",
    "contratante_cnpj": "CPF/CNPJ do contratante",
    "contratante_nome_razao": "Nome/Razão social",
    "contratante_email": "E-mail do contratante",
    "contratante_tel": "Telefone do contratante",
    "tipo_contratante": "Tipo do contratante",
    "contratante_cep": "CEP do contratante",
    "contratante_tipo_logradouro": "Tipo de logradouro do contratante",
    "contratante_logradouro": "Logradouro do contratante",
    "contratante_numero": "Número do contratante",
    "contratante_bairro": "Bairro do contratante",
    "contratante_cidade": "Cidade do contratante",
    "contratante_uf": "UF do contratante",
    "obra_cep": "CEP da obra",
    "obra_tipo_logradouro": "Tipo de logradouro da obra",
    "obra_logradouro": "Logradouro da obra",
    "obra_numero": "Número da obra",
    "obra_bairro": "Bairro da obra",
    "obra_cidade": "Cidade da obra",
    "obra_uf": "UF da obra",
    "obra_telefone": "Telefone da obra",
    "tipologia": "Tipologia",
    "descricao_servico": "Descrição do serviço",
    "numero_contrato": "Número do contrato",
    "data_celebracao": "Data de celebração",
    "data_inicio": "Data de início",
    "previsao_termino": "Previsão de término",
}


def load_config() -> dict:
    try:
        if CONFIG_PATH.exists():
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return {"login": str(data.get("login", ""))}
    except Exception:
        pass
    return {"login": ""}


def save_config(login: str) -> None:
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    CONFIG_PATH.write_text(json.dumps({"login": login.strip()}, ensure_ascii=False, indent=2), encoding="utf-8")


def unique_name(filename: str, used_lower: set[str]) -> str:
    path = Path(filename)
    stem = path.stem
    suffix = path.suffix
    candidate = path.name
    index = 1
    while candidate.lower() in used_lower:
        candidate = f"{stem}_{index}{suffix}"
        index += 1
    used_lower.add(candidate.lower())
    return candidate


def prepare_input_files(input_dir: Path, sources: Iterable[str]) -> Tuple[List[Path], Optional[Path]]:
    source_paths = [Path(s).resolve() for s in sources]
    if not source_paths:
        raise ValueError("Nenhum formulario selecionado.")

    for source in source_paths:
        if source.suffix.lower() != ".docx":
            raise ValueError(f"Arquivo nao e .docx: {source}")
        if not source.exists():
            raise FileNotFoundError(f"Arquivo nao encontrado: {source}")

    input_dir.mkdir(parents=True, exist_ok=True)

    copied: List[Path] = []
    backup_dir: Optional[Path] = None
    timestamp = time.strftime("%Y%m%d_%H%M%S")

    with tempfile.TemporaryDirectory(prefix="rrt_gui_") as tmp:
        tmp_dir = Path(tmp)
        staged: List[Path] = []
        used_selected: set[str] = set()
        for source in source_paths:
            name = unique_name(source.name, used_selected)
            staged_path = tmp_dir / name
            shutil.copy2(source, staged_path)
            staged.append(staged_path)

        existing_docx = sorted(p for p in input_dir.glob("*.docx") if p.is_file())
        if existing_docx:
            backup_dir = input_dir / "_backup_gui" / timestamp
            backup_dir.mkdir(parents=True, exist_ok=True)
            used_backup: set[str] = set()
            for old in existing_docx:
                backup_name = unique_name(old.name, used_backup)
                shutil.move(str(old), str(backup_dir / backup_name))

        for staged_path in staged:
            dest = input_dir / staged_path.name
            shutil.copy2(staged_path, dest)
            copied.append(dest)

    return copied, backup_dir


def project_worker_command(base_dir: Path) -> List[str]:
    if getattr(sys, "frozen", False):
        worker = app_worker_path()
        if not worker.exists():
            raise FileNotFoundError(f"Pacote incompleto: worker de automacao nao encontrado em '{worker}'.")
        return [str(worker)]
    return [sys.executable, str(base_dir / "executar_lote_formularios.py")]


def parse_txt_values(path: Path) -> Dict[str, str]:
    data: Dict[str, str] = {}
    try:
        lines = path.read_text(encoding="utf-8-sig").splitlines()
    except Exception:
        return data
    i = 0
    while i < len(lines):
        m = KEY_RE.match(lines[i].strip())
        if not m:
            i += 1
            continue
        key, first = m.group(1).strip(), m.group(2).strip()
        if key in MULTILINE_KEYS:
            values = [first]
            j = i + 1
            while j < len(lines):
                stripped = lines[j].strip()
                if KEY_RE.match(stripped) or stripped.startswith("#"):
                    break
                values.append(lines[j])
                j += 1
            data[key] = "\n".join(values).strip()
            i = j
        else:
            data[key] = first
            i += 1
    return data


def str_to_bool(value: str) -> bool:
    return str(value or "").strip().lower() in {"sim", "s", "yes", "true", "1"}


def only_digits(value: str) -> str:
    return re.sub(r"\D+", "", str(value or ""))


def parse_br_date(value: str) -> Optional[date]:
    try:
        return datetime.strptime(str(value).strip(), "%d/%m/%Y").date()
    except Exception:
        return None


class ScrollFrame(ttk.Frame):
    def __init__(self, parent: tk.Widget) -> None:
        super().__init__(parent)
        self.canvas = tk.Canvas(self, highlightthickness=0, background=DOC_PANEL)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = ttk.Frame(self.canvas)
        self.window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.pack(side=LEFT, fill=BOTH, expand=True)
        self.scrollbar.pack(side=RIGHT, fill=Y)
        self.inner.bind("<Configure>", self._on_inner_configure)
        self.canvas.bind("<Configure>", self._on_canvas_configure)

    def _on_inner_configure(self, _event: tk.Event) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas_configure(self, event: tk.Event) -> None:
        self.canvas.itemconfigure(self.window_id, width=event.width)


class ActivityRow:
    def __init__(
        self,
        parent: ttk.Frame,
        prefix: str,
        code: str,
        state: Dict[str, object],
        units: List[str],
        row: int,
        on_change,
    ) -> None:
        self.prefix = prefix
        self.slot_id = code
        self.code = str(state.get("code", "") or code)
        self.occurrence = int(state.get("occurrence", 1) or 1)
        self.max_occurrences = int(state.get("max_occurrences", 1) or 1)
        self.state = state
        self.on_change = on_change
        self.initialized = False
        unit = str(state.get("unit", "") or "m²")
        if unit and unit not in units:
            units = units + [unit]

        self.checked_var = BooleanVar(value=bool(state.get("selected", False)))
        self.qty_var = StringVar(value=str(state.get("quantity", "") or ""))
        self.unit_var = StringVar(value=unit)

        self.check = ttk.Checkbutton(parent, variable=self.checked_var, command=self.update_state)
        self.check.grid(row=row, column=0, sticky="n", padx=(0, 6), pady=3)
        occurrence_label = (
            ""
            if self.max_occurrences <= 1
            else f" | ocorrencia {self.occurrence} de {self.max_occurrences}"
        )
        ttk.Label(parent, text=f"{self.code} - {state.get('label', '')}{occurrence_label}", wraplength=560).grid(row=row, column=1, sticky="ew", pady=3)
        self.qty_entry = ttk.Entry(parent, textvariable=self.qty_var, width=12)
        self.qty_entry.grid(row=row, column=2, sticky="ew", padx=(8, 4), pady=3)
        self.unit_combo = ttk.Combobox(parent, textvariable=self.unit_var, values=units, width=10)
        self.unit_combo.grid(row=row, column=3, sticky="ew", pady=3)
        parent.columnconfigure(1, weight=1)

        self.qty_var.trace_add("write", lambda *_: self.update_state())
        self.unit_var.trace_add("write", lambda *_: self.update_state())
        self.update_state()
        self.initialized = True

    def update_state(self) -> None:
        enabled = self.checked_var.get()
        self.state["selected"] = enabled
        self.state["quantity"] = self.qty_var.get().strip()
        self.state["unit"] = self.unit_var.get().strip()
        self.qty_entry.configure(state="normal" if enabled else "disabled")
        self.unit_combo.configure(state="readonly" if enabled else "disabled")
        if self.initialized:
            self.on_change()


class FormCreatorWindow:
    CONTRATANTE_CADASTRADO_OPTIONAL_FIELDS = {
        "tipo_contratante",
        "contratante_email",
        "contratante_tel",
        "contratante_cep",
        "contratante_tipo_logradouro",
        "contratante_logradouro",
        "contratante_numero",
        "contratante_complemento",
        "contratante_bairro",
        "contratante_cidade",
        "contratante_uf",
        "contratante_pais",
    }

    FIELD_GROUPS = [
        ("Contratante", [
            ("contratante_cadastrado_cau", "Cliente cadastrado no CAU?"),
            ("tipo_contratante", "Tipo do contratante"),
            ("contratante_cnpj", "CPF/CNPJ"),
            ("contratante_nome_razao", "Nome/Razão social"),
            ("contratante_email", "E-mail"),
            ("contratante_tel", "Telefone"),
            ("contratante_cep", "CEP"),
            ("contratante_tipo_logradouro", "Tipo de logradouro"),
            ("contratante_logradouro", "Logradouro"),
            ("contratante_numero", "Número"),
            ("contratante_complemento", "Complemento"),
            ("contratante_bairro", "Bairro"),
            ("contratante_cidade", "Cidade"),
            ("contratante_uf", "UF"),
            ("contratante_pais", "País"),
        ]),
        ("Obra ou serviço", [
            ("obra_cep", "CEP"),
            ("obra_tipo_logradouro", "Tipo de logradouro"),
            ("obra_logradouro", "Logradouro"),
            ("obra_numero", "Número"),
            ("obra_complemento", "Complemento"),
            ("obra_bairro", "Bairro"),
            ("obra_cidade", "Cidade"),
            ("obra_uf", "UF"),
            ("obra_pais", "País"),
            ("obra_telefone", "Telefone"),
        ]),
        ("Serviço e contrato", [
            ("tipologia", "Tipologia"),
            ("numero_contrato", "Número do contrato"),
            ("data_celebracao", "Data de celebração (dd/mm/aaaa)"),
            ("data_inicio", "Data de início (dd/mm/aaaa)"),
            ("previsao_termino", "Previsão de término (dd/mm/aaaa)"),
        ]),
    ]

    DEFAULTS = {
        "forma_participacao": "INDIVIDUAL",
        "contratante_cadastrado_cau": "nao",
        "contratante_uf": "SP",
        "contratante_pais": "Brasil",
        "obra_uf": "SP",
        "obra_pais": "Brasil",
        "ponto_aereo": "nao",
        "valor_honorarios": "130,68",
        "justificativa_valor": "",
    }

    def __init__(self, parent: Tk, on_save) -> None:
        self.on_save = on_save
        self.window = tk.Toplevel(parent)
        self.window.title("Criar formulário")
        self.window.geometry("760x720")
        self.window.minsize(680, 560)
        self.window.configure(bg=DOC_BG)
        self.vars: Dict[str, StringVar] = {
            key: StringVar(value=value) for key, value in self.DEFAULTS.items()
        }
        self.vars["tipo_rrt"] = StringVar(value="simples")
        self.vars["area_total_m2"] = StringVar(value="")
        self.field_widgets: Dict[str, ttk.Widget] = {}

        header = ttk.Frame(self.window, padding=(12, 12, 12, 6))
        header.pack(fill=X)
        ttk.Label(header, text="Criar formulário Word", style="Status.TLabel").pack(side=LEFT)
        ttk.Button(header, text="Salvar e validar", command=self._save).pack(side=RIGHT)

        scroll = ScrollFrame(self.window)
        scroll.pack(fill=BOTH, expand=True, padx=12, pady=(0, 12))
        content = scroll.inner
        content.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(content, text="Tipo de RRT").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        type_combo = ttk.Combobox(
            content,
            textvariable=self.vars["tipo_rrt"],
            values=["simples", "minimo"],
            state="readonly",
        )
        type_combo.grid(row=row, column=1, sticky="ew", pady=4)
        type_combo.bind("<<ComboboxSelected>>", lambda _event: self._toggle_area())
        row += 1

        self.area_label = ttk.Label(content, text="Área total em m²")
        self.area_entry = ttk.Entry(content, textvariable=self.vars["area_total_m2"])
        self.area_row = row
        row += 1

        ttk.Label(content, text="Forma de participação").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.vars["forma_participacao"]).grid(row=row, column=1, sticky="ew", pady=4)
        row += 1

        for title, fields in self.FIELD_GROUPS:
            ttk.Label(content, text=title, style="Status.TLabel").grid(
                row=row, column=0, columnspan=2, sticky="w", pady=(12, 4)
            )
            row += 1
            for key, label in fields:
                self.vars.setdefault(key, StringVar(value=""))
                ttk.Label(content, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
                if key == "contratante_cadastrado_cau":
                    widget = ttk.Combobox(
                        content,
                        textvariable=self.vars[key],
                        values=["nao", "sim"],
                        state="readonly",
                    )
                    widget.bind("<<ComboboxSelected>>", lambda _event: self._toggle_contratante_fields())
                else:
                    widget = ttk.Entry(content, textvariable=self.vars[key])
                widget.grid(row=row, column=1, sticky="ew", pady=4)
                self.field_widgets[key] = widget
                row += 1

        ttk.Label(content, text="Descrição do serviço").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.description = tk.Text(content, height=8, wrap="word", font=("Segoe UI", 9))
        self.description.grid(row=row, column=1, sticky="ew", pady=4)
        row += 1

        ttk.Label(content, text="Ponto aéreo").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Combobox(
            content,
            textvariable=self.vars["ponto_aereo"],
            values=["nao", "sim"],
            state="readonly",
        ).grid(row=row, column=1, sticky="ew", pady=4)

        self._toggle_area()
        self._toggle_contratante_fields()
        self.window.transient(parent)
        self.window.update_idletasks()
        width = self.window.winfo_width()
        height = self.window.winfo_height()
        x = max(parent.winfo_rootx() + (parent.winfo_width() - width) // 2, 0)
        y = max(parent.winfo_rooty() + (parent.winfo_height() - height) // 2, 0)
        self.window.geometry(f"{width}x{height}+{x}+{y}")
        self.window.lift()

    def _toggle_area(self) -> None:
        if self.vars["tipo_rrt"].get() == "minimo":
            self.area_label.grid(row=self.area_row, column=0, sticky="w", padx=(0, 8), pady=4)
            self.area_entry.grid(row=self.area_row, column=1, sticky="ew", pady=4)
        else:
            self.area_label.grid_remove()
            self.area_entry.grid_remove()

    def _toggle_contratante_fields(self) -> None:
        cadastrado = str_to_bool(self.vars["contratante_cadastrado_cau"].get())
        for key in self.CONTRATANTE_CADASTRADO_OPTIONAL_FIELDS:
            widget = self.field_widgets.get(key)
            if widget:
                widget.configure(state="disabled" if cadastrado else "normal")

    def _save(self) -> None:
        values = {key: variable.get().strip() for key, variable in self.vars.items()}
        if str_to_bool(values.get("contratante_cadastrado_cau", "")):
            for key in self.CONTRATANTE_CADASTRADO_OPTIONAL_FIELDS:
                values[key] = ""
        values["descricao_servico"] = self.description.get("1.0", END).strip()
        self.on_save(values)

    def close(self) -> None:
        if self.window.winfo_exists():
            self.window.destroy()


class DescritivoWindow:
    """Generate RRT technical descriptions without touching RRT flows."""

    def __init__(self, parent: Tk) -> None:
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title("Descritivo RRT")
        self.window.geometry("920x680")
        self.window.minsize(820, 600)
        self.window.configure(bg=DOC_BG)
        self.image_paths: List[Path] = []
        self.generated_path: Optional[Path] = None
        self.running = False

        default_output = app_descriptions_dir()
        default_output.mkdir(parents=True, exist_ok=True)

        self.api_key_var = StringVar(value="")
        self.model_var = StringVar(value=DEFAULT_DESCRITIVO_MODEL)
        self.output_dir_var = StringVar(value=str(default_output))
        self.status_var = StringVar(value="Selecione imagens/PDFs e marque os itens declarados do stand.")
        self.save_key_var = BooleanVar(value=has_saved_openai_key())
        self.saved_key_status_var = StringVar(value=self._saved_key_status())
        self.fields: Dict[str, StringVar] = {
            "cliente": StringVar(value=""),
            "evento": StringVar(value=""),
            "local": StringVar(value=""),
            "stand_identificacao": StringVar(value=""),
            "area_stand": StringVar(value=""),
            "area_mezanino": StringVar(value=""),
            "capacidade_mezanino": StringVar(value=""),
            "escopo": StringVar(value=""),
            "tipo_estrutura": StringVar(value=""),
            "uso_mezanino": StringVar(value=""),
            "observacoes": StringVar(value=""),
        }
        self.flags: Dict[str, BooleanVar] = {
            "autoportante": BooleanVar(value=True),
            "testeira_aerea": BooleanVar(value=False),
            "piso_elevado": BooleanVar(value=True),
            "piso_pavilhao": BooleanVar(value=False),
            "eletrica": BooleanVar(value=False),
            "acessibilidade": BooleanVar(value=False),
            "escada": BooleanVar(value=True),
            "guarda_corpo": BooleanVar(value=True),
            "estrutura_metalica": BooleanVar(value=True),
            "memorial_calculo": BooleanVar(value=False),
        }

        header = ttk.Frame(self.window, padding=(12, 12, 12, 6))
        header.pack(fill=X)
        ttk.Label(header, text="Descritivo RRT", style="Status.TLabel").pack(side=LEFT)
        self.generate_button = ttk.Button(header, text="Gerar descritivo RRT TXT", command=self.generate, style="Primary.TButton")
        self.generate_button.pack(side=RIGHT, padx=(0, 8))

        scroll = ScrollFrame(self.window)
        scroll.pack(fill=BOTH, expand=True, padx=12, pady=(0, 8))
        content = scroll.inner
        content.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(content, text="Chave OpenAI").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.api_key_var, show="*").grid(row=row, column=1, sticky="ew", pady=4)
        key_hint = (
            "Campo temporario. Se houver chave salva ou OPENAI_API_KEY, pode ficar vazio."
            if (has_saved_openai_key() or available_api_key())
            else "Cole a chave aqui, salve neste computador ou configure OPENAI_API_KEY."
        )
        ttk.Label(content, text=key_hint, style="Small.TLabel").grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        key_actions = ttk.Frame(content)
        key_actions.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Checkbutton(
            key_actions,
            text="Salvar/usar chave neste computador",
            variable=self.save_key_var,
        ).pack(side=LEFT)
        ttk.Button(key_actions, text="Salvar chave agora", command=self.save_key_now).pack(side=LEFT, padx=(8, 0))
        ttk.Button(key_actions, text="Apagar chave salva", command=self.clear_saved_key).pack(side=LEFT, padx=(8, 0))
        ttk.Label(key_actions, textvariable=self.saved_key_status_var, style="Small.TLabel").pack(side=LEFT, padx=(10, 0))
        row += 1

        ttk.Label(content, text="Modelo").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.model_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Label(content, text="Pode ser alterado por DOC_RRT_OPENAI_MODEL.", style="Small.TLabel").grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        ttk.Label(content, text="Salvar em").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.output_dir_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(content, text="Escolher pasta", command=self.choose_output_dir).grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        ttk.Label(content, text="Imagens do stand").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        image_box = ttk.Frame(content)
        image_box.grid(row=row, column=1, columnspan=2, sticky="nsew", pady=4)
        image_box.columnconfigure(0, weight=1)
        self.image_listbox = tk.Listbox(image_box, height=5, font=("Segoe UI", 9))
        self.image_listbox.grid(row=0, column=0, sticky="ew")
        image_actions = ttk.Frame(image_box)
        image_actions.grid(row=0, column=1, sticky="n", padx=(8, 0))
        ttk.Button(image_actions, text="Adicionar", command=self.choose_images).pack(fill=X)
        ttk.Button(image_actions, text="Remover", command=self.remove_selected_images).pack(fill=X, pady=(6, 0))
        ttk.Button(image_actions, text="Limpar", command=self.clear_images).pack(fill=X, pady=(6, 0))
        row += 1

        flags_box = ttk.LabelFrame(content, text="Itens declarados", padding=8)
        flags_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        for index, (key, label) in enumerate(
            [
                ("autoportante", "Autoportante"),
                ("testeira_aerea", "Testeira aérea"),
                ("piso_elevado", "Piso elevado"),
                ("piso_pavilhao", "Piso pavilhão"),
                ("eletrica", "Elétrica"),
                ("acessibilidade", "Acessibilidade"),
                ("escada", "Escada"),
                ("guarda_corpo", "Guarda-corpo"),
                ("estrutura_metalica", "Estrutura metálica/mista"),
                ("memorial_calculo", "Memorial de cálculo disponível"),
            ]
        ):
            ttk.Checkbutton(flags_box, text=label, variable=self.flags[key]).grid(
                row=index // 3,
                column=index % 3,
                sticky="w",
                padx=(0, 18),
                pady=3,
            )
        row += 1

        ttk.Label(content, text="Resultado").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.preview = ScrolledText(content, height=10, wrap="word", font=("Segoe UI", 9))
        self.preview.grid(row=row, column=1, columnspan=2, sticky="nsew", pady=4)
        row += 1

        action_row = ttk.Frame(content)
        action_row.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(6, 0))
        ttk.Button(action_row, text="Salvar TXT do texto atual", command=self.save_current_text).pack(side=LEFT)
        ttk.Button(action_row, text="Copiar texto", command=self.copy_text).pack(side=LEFT, padx=(8, 0))
        ttk.Button(action_row, text="Salvar prompt sem API", command=self.save_prompt_only).pack(side=LEFT, padx=(8, 0))
        row += 1

        ttk.Label(
            content,
            text="As imagens e PDFs selecionados sao enviados para a OpenAI somente quando voce clica em gerar descritivo.",
            style="Small.TLabel",
            wraplength=760,
        ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(10, 0))

        footer = ttk.Frame(self.window, padding=(12, 0, 12, 10))
        footer.pack(fill=X)
        ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel", wraplength=880).pack(side=LEFT, fill=X, expand=True)

        self.window.transient(parent)
        self.window.update_idletasks()
        width = self.window.winfo_width()
        height = self.window.winfo_height()
        x = max(parent.winfo_rootx() + (parent.winfo_width() - width) // 2, 0)
        y = max(parent.winfo_rooty() + (parent.winfo_height() - height) // 2, 0)
        self.window.geometry(f"{width}x{height}+{x}+{y}")
        self.window.lift()

    def _saved_key_status(self) -> str:
        if has_saved_openai_key():
            return "Chave salva localmente."
        if available_api_key():
            return "OPENAI_API_KEY detectada."
        return "Nenhuma chave salva."

    def _refresh_saved_key_status(self) -> None:
        self.saved_key_status_var.set(self._saved_key_status())

    def save_key_now(self) -> None:
        key = self.api_key_var.get().strip()
        if not key:
            messagebox.showwarning(APP_TITLE, "Cole a chave OpenAI no campo antes de salvar.", parent=self.window)
            return
        try:
            save_openai_key(key)
        except KeyStoreError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        self.save_key_var.set(True)
        self.api_key_var.set("")
        self._refresh_saved_key_status()
        messagebox.showinfo(APP_TITLE, "Chave OpenAI salva neste usuario do Windows.", parent=self.window)

    def clear_saved_key(self) -> None:
        if not has_saved_openai_key():
            self._refresh_saved_key_status()
            return
        if not messagebox.askyesno(APP_TITLE, "Apagar a chave OpenAI salva neste computador?", parent=self.window):
            return
        try:
            clear_openai_key()
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui apagar a chave: {exc}", parent=self.window)
            return
        self.save_key_var.set(False)
        self._refresh_saved_key_status()
        messagebox.showinfo(APP_TITLE, "Chave OpenAI apagada deste computador.", parent=self.window)

    def choose_images(self) -> None:
        selected = filedialog.askopenfilenames(
            parent=self.window,
            title="Selecionar imagens ou PDFs do stand",
            filetypes=[
                ("Imagens e PDFs", "*.jpg *.jpeg *.png *.webp *.pdf"),
                ("Imagens", "*.jpg *.jpeg *.png *.webp"),
                ("PDF", "*.pdf"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not selected:
            return
        existing = {str(path).lower() for path in self.image_paths}
        for item in selected:
            path = Path(item).resolve()
            key = str(path).lower()
            if key not in existing:
                self.image_paths.append(path)
                existing.add(key)
        self._refresh_images()

    def remove_selected_images(self) -> None:
        indexes = list(self.image_listbox.curselection())
        if not indexes:
            return
        for index in reversed(indexes):
            if 0 <= index < len(self.image_paths):
                self.image_paths.pop(index)
        self._refresh_images()

    def clear_images(self) -> None:
        self.image_paths = []
        self._refresh_images()

    def _refresh_images(self) -> None:
        self.image_listbox.delete(0, END)
        for path in self.image_paths:
            self.image_listbox.insert(END, str(path))
        self.status_var.set(f"{len(self.image_paths)} arquivo(s) selecionado(s).")

    def choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(parent=self.window, title="Escolher pasta para salvar o descritivo RRT")
        if selected:
            self.output_dir_var.set(selected)

    def _data(self) -> dict:
        data = {key: variable.get().strip() for key, variable in self.fields.items()}
        for key, variable in self.flags.items():
            data[key] = bool(variable.get())
        return data

    def _set_generation_buttons(self, state: str) -> None:
        self.generate_button.configure(state=state)

    def _api_key(self) -> str:
        typed = self.api_key_var.get().strip()
        if typed:
            return typed
        env_key = available_api_key()
        if env_key:
            return env_key
        if self.save_key_var.get() and has_saved_openai_key():
            return load_openai_key()
        return ""

    def generate(self) -> None:
        if self.running:
            return
        output_dir = self.output_dir_var.get().strip()
        if not output_dir:
            messagebox.showwarning(APP_TITLE, "Escolha a pasta onde o TXT sera salvo.", parent=self.window)
            return
        try:
            api_key = self._api_key()
        except KeyStoreError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        if not api_key:
            messagebox.showwarning(
                APP_TITLE,
                "Informe uma chave OpenAI, salve a chave neste computador ou configure OPENAI_API_KEY.",
                parent=self.window,
            )
            return
        typed_key = self.api_key_var.get().strip()
        if typed_key and self.save_key_var.get():
            try:
                save_openai_key(typed_key)
                self.api_key_var.set("")
                self._refresh_saved_key_status()
            except KeyStoreError as exc:
                messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
                return
        data = self._data()
        model = self.model_var.get().strip() or DEFAULT_DESCRITIVO_MODEL
        images = list(self.image_paths)
        self.running = True
        self._set_generation_buttons("disabled")
        self.status_var.set("Gerando descritivo de RRT com OpenAI...")

        def worker() -> None:
            try:
                text = generate_descritivo(api_key=api_key, model=model, image_paths=images, data=data)
                path = write_descritivo_txt(output_dir, text, data)
                self.window.after(0, lambda: self._finish_generation(text, path, None))
            except Exception as exc:
                self.window.after(0, lambda exc=exc: self._finish_generation("", None, exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_generation(self, text: str, path: Optional[Path], error: Optional[BaseException]) -> None:
        if not self.window.winfo_exists():
            return
        self.running = False
        self._set_generation_buttons("normal")
        if error:
            message = str(error)
            if not isinstance(error, DescritivoError):
                message = f"Falha ao gerar descritivo: {error}"
            self.status_var.set(message)
            messagebox.showerror(APP_TITLE, message, parent=self.window)
            return
        self.preview.delete("1.0", END)
        self.preview.insert("1.0", text)
        self.generated_path = path
        self.status_var.set(f"Descritivo salvo em: {path}")
        self.copy_text(show_message=False)

    def save_current_text(self) -> None:
        text = self.preview.get("1.0", END).strip()
        if not text:
            messagebox.showwarning(APP_TITLE, "Nao ha descritivo para salvar.", parent=self.window)
            return
        output_dir = self.output_dir_var.get().strip()
        if not output_dir:
            self.choose_output_dir()
            output_dir = self.output_dir_var.get().strip()
        if not output_dir:
            return
        try:
            path = write_descritivo_txt(output_dir, text, self._data())
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui salvar o TXT: {exc}", parent=self.window)
            return
        self.generated_path = path
        self.status_var.set(f"Descritivo salvo em: {path}")

    def copy_text(self, *, show_message: bool = True) -> None:
        text = self.preview.get("1.0", END).strip()
        if not text:
            if show_message:
                messagebox.showwarning(APP_TITLE, "Nao ha texto para copiar.", parent=self.window)
            return
        self.parent.clipboard_clear()
        self.parent.clipboard_append(text)
        if show_message:
            messagebox.showinfo(APP_TITLE, "Descritivo copiado para a area de transferencia.", parent=self.window)

    def save_prompt_only(self) -> None:
        output_dir = self.output_dir_var.get().strip()
        if not output_dir:
            self.choose_output_dir()
            output_dir = self.output_dir_var.get().strip()
        if not output_dir:
            return
        try:
            folder = Path(output_dir).resolve()
            folder.mkdir(parents=True, exist_ok=True)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = folder / f"prompt_descritivo_{timestamp}.txt"
            image_lines = "\n".join(f"- {path}" for path in self.image_paths) or "- nenhum arquivo selecionado"
            content = build_descritivo_prompt(self._data()) + "\n\nImagens/PDFs selecionados:\n" + image_lines + "\n"
            path.write_text(content, encoding="utf-8")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui salvar o prompt: {exc}", parent=self.window)
            return
        self.status_var.set(f"Prompt salvo em: {path}")


class CalculoMezaninoWindow:
    """Generate the mezzanine calculation memorial as a final letterhead PDF."""

    WINDOW_TITLE = "Cálculo Mezanino"
    HEADER_TEXT = "Cálculo Mezanino"
    INITIAL_STATUS = "Selecione os PDFs obrigatorios para gerar o calculo do mezanino."
    PDF_BOX_TITLE = "Calculo do mezanino por IA com PDFs"
    PROJECT_LABEL = "Projeto tecnico/3D PDF"
    MANUAL_LABEL = "Manual expositor/local PDF"
    SUPPLEMENTAL_LABEL = "Complementar PDF opcional"
    PROJECT_DIALOG_TITLE = "Selecionar PDF do projeto tecnico/3D"
    MANUAL_DIALOG_TITLE = "Selecionar PDF do manual do expositor/local"
    SUPPLEMENTAL_DIALOG_TITLE = "Selecionar PDF complementar"
    OUTPUT_DIALOG_TITLE = "Escolher pasta para salvar o calculo do mezanino em PDF"
    MISSING_PDF_MESSAGE = "Selecione o PDF do projeto/3D e o PDF do manual antes de gerar o calculo do mezanino."
    DOCUMENT_KIND = "calculo do mezanino"
    PROMPT_FILENAME = None
    FILENAME_PREFIX = "calculo_mezanino"
    MANUAL_REQUIRED = True

    def __init__(self, parent: Tk) -> None:
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title(self.WINDOW_TITLE)
        self.window.geometry("920x680")
        self.window.minsize(820, 600)
        self.window.configure(bg=DOC_BG)
        self.generated_pdf_path: Optional[Path] = None
        self.generated_pdf_bytes: Optional[bytes] = None
        self.generated_pdf_name = ""
        self.running = False

        default_output = app_descriptions_dir()
        default_output.mkdir(parents=True, exist_ok=True)

        self.api_key_var = StringVar(value="")
        self.save_key_var = BooleanVar(value=has_saved_openai_key())
        self.saved_key_status_var = StringVar(value=self._saved_key_status())
        self.model_var = StringVar(value=DEFAULT_MEMORIAL_AI_MODEL)
        self.output_dir_var = StringVar(value=str(default_output))
        self.project_pdf_var = StringVar(value="")
        self.manual_pdf_var = StringVar(value="")
        self.supplemental_pdf_var = StringVar(value="")
        self.status_var = StringVar(value=self.INITIAL_STATUS)

        header = ttk.Frame(self.window, padding=(12, 12, 12, 6))
        header.pack(fill=X)
        ttk.Label(header, text=self.HEADER_TEXT, style="Status.TLabel").pack(side=LEFT)
        self.generate_button = ttk.Button(header, text="Gerar PDF final", command=self.generate_pdf, style="Primary.TButton")
        self.generate_button.pack(side=RIGHT, padx=(0, 8))

        scroll = ScrollFrame(self.window)
        scroll.pack(fill=BOTH, expand=True, padx=12, pady=(0, 8))
        content = scroll.inner
        content.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(content, text="Chave OpenAI").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.api_key_var, show="*").grid(row=row, column=1, sticky="ew", pady=4)
        key_hint = (
            "Campo temporario. Se houver chave salva ou OPENAI_API_KEY, pode ficar vazio."
            if (has_saved_openai_key() or available_api_key())
            else "Cole a chave aqui, salve neste computador ou configure OPENAI_API_KEY."
        )
        ttk.Label(content, text=key_hint, style="Small.TLabel").grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        key_actions = ttk.Frame(content)
        key_actions.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Checkbutton(
            key_actions,
            text="Salvar/usar chave neste computador",
            variable=self.save_key_var,
        ).pack(side=LEFT)
        ttk.Button(key_actions, text="Salvar chave agora", command=self.save_key_now).pack(side=LEFT, padx=(8, 0))
        ttk.Button(key_actions, text="Apagar chave salva", command=self.clear_saved_key).pack(side=LEFT, padx=(8, 0))
        ttk.Label(key_actions, textvariable=self.saved_key_status_var, style="Small.TLabel").pack(side=LEFT, padx=(10, 0))
        row += 1

        ttk.Label(content, text="Salvar em").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.output_dir_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(content, text="Escolher pasta", command=self.choose_output_dir).grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        pdf_box = ttk.LabelFrame(content, text=self.PDF_BOX_TITLE, padding=8)
        pdf_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        pdf_box.columnconfigure(1, weight=1)

        ttk.Label(pdf_box, text=self.PROJECT_LABEL).grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.project_pdf_var).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(pdf_box, text="Escolher", command=self.choose_project_pdf).grid(row=0, column=2, padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text=self.MANUAL_LABEL).grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.manual_pdf_var).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(pdf_box, text="Escolher", command=self.choose_manual_pdf).grid(row=1, column=2, padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text=self.SUPPLEMENTAL_LABEL).grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.supplemental_pdf_var).grid(row=2, column=1, sticky="ew", pady=4)
        ttk.Button(pdf_box, text="Escolher", command=self.choose_supplemental_pdf).grid(row=2, column=2, padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text="Modelo IA").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.model_var).grid(row=3, column=1, sticky="ew", pady=4)
        ttk.Label(pdf_box, text="Pode ser alterado por DOC_RRT_MEMORIAL_MODEL.", style="Small.TLabel").grid(row=3, column=2, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text="Dados complementares opcionais").grid(row=4, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.extra_text = ScrolledText(pdf_box, height=5, wrap="word", font=("Segoe UI", 9))
        self.extra_text.grid(row=4, column=1, columnspan=2, sticky="ew", pady=4)
        row += 1

        ttk.Label(content, text="Previa do memorial").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.preview = ScrolledText(content, height=10, wrap="word", font=("Segoe UI", 9))
        self.preview.grid(row=row, column=1, columnspan=2, sticky="nsew", pady=4)
        row += 1

        action_row = ttk.Frame(content)
        action_row.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(6, 0))
        self.save_pdf_button = ttk.Button(action_row, text="Salvar PDF pronto", command=self.save_generated_pdf, state="disabled")
        self.save_pdf_button.pack(side=LEFT)
        ttk.Button(action_row, text="Copiar previa", command=self.copy_preview).pack(side=LEFT, padx=(8, 0))
        row += 1

        ttk.Label(
            content,
            text=(
                "O programa envia os PDFs e o papel timbrado interno para a OpenAI somente ao clicar em Gerar PDF final. "
                "A saida publica deste fluxo e somente o PDF final escolhido pelo usuario."
            ),
            style="Small.TLabel",
            wraplength=820,
        ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(10, 0))

        footer = ttk.Frame(self.window, padding=(12, 0, 12, 10))
        footer.pack(fill=X)
        ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel", wraplength=880).pack(side=LEFT, fill=X, expand=True)

        self.window.transient(parent)
        self.window.update_idletasks()
        width = self.window.winfo_width()
        height = self.window.winfo_height()
        x = max(parent.winfo_rootx() + (parent.winfo_width() - width) // 2, 0)
        y = max(parent.winfo_rooty() + (parent.winfo_height() - height) // 2, 0)
        self.window.geometry(f"{width}x{height}+{x}+{y}")
        self.window.lift()

    def _saved_key_status(self) -> str:
        if has_saved_openai_key():
            return "Chave salva localmente."
        if available_api_key():
            return "OPENAI_API_KEY detectada."
        return "Nenhuma chave salva."

    def _refresh_saved_key_status(self) -> None:
        self.saved_key_status_var.set(self._saved_key_status())

    def save_key_now(self) -> None:
        key = self.api_key_var.get().strip()
        if not key:
            messagebox.showwarning(APP_TITLE, "Cole a chave OpenAI no campo antes de salvar.", parent=self.window)
            return
        try:
            save_openai_key(key)
        except KeyStoreError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        self.save_key_var.set(True)
        self.api_key_var.set("")
        self._refresh_saved_key_status()
        messagebox.showinfo(APP_TITLE, "Chave OpenAI salva neste usuario do Windows.", parent=self.window)

    def clear_saved_key(self) -> None:
        if not has_saved_openai_key():
            self._refresh_saved_key_status()
            return
        if not messagebox.askyesno(APP_TITLE, "Apagar a chave OpenAI salva neste computador?", parent=self.window):
            return
        try:
            clear_openai_key()
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui apagar a chave: {exc}", parent=self.window)
            return
        self.save_key_var.set(False)
        self._refresh_saved_key_status()
        messagebox.showinfo(APP_TITLE, "Chave OpenAI apagada deste computador.", parent=self.window)

    def choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(parent=self.window, title=self.OUTPUT_DIALOG_TITLE)
        if selected:
            self.output_dir_var.set(selected)

    def choose_project_pdf(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title=self.PROJECT_DIALOG_TITLE,
            filetypes=[("PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.project_pdf_var.set(selected)

    def choose_manual_pdf(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title=self.MANUAL_DIALOG_TITLE,
            filetypes=[("PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.manual_pdf_var.set(selected)

    def choose_supplemental_pdf(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title=self.SUPPLEMENTAL_DIALOG_TITLE,
            filetypes=[("PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.supplemental_pdf_var.set(selected)

    def _set_generation_buttons(self, state: str) -> None:
        self.generate_button.configure(state=state)
        ready_state = "normal" if state == "normal" and self.generated_pdf_bytes else "disabled"
        self.save_pdf_button.configure(state=ready_state)

    def _api_key(self) -> str:
        typed = self.api_key_var.get().strip()
        if typed:
            return typed
        env_key = available_api_key()
        if env_key:
            return env_key
        if self.save_key_var.get() and has_saved_openai_key():
            return load_openai_key()
        return ""

    def _data(self) -> dict:
        supplemental_pdf = self.supplemental_pdf_var.get().strip()
        return {
            "dados_complementares": self.extra_text.get("1.0", END).strip(),
            "descritivo_pdf_nome": Path(supplemental_pdf).name if supplemental_pdf else "",
            "modo_saida": "AUTO",
        }

    def _generated_pdf_name(self) -> str:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        return f"{self.FILENAME_PREFIX}_{timestamp}.pdf"

    def generate_pdf(self) -> None:
        if self.running:
            return
        project_pdf = self.project_pdf_var.get().strip()
        manual_pdf = self.manual_pdf_var.get().strip()
        supplemental_pdf = self.supplemental_pdf_var.get().strip() or None
        if not project_pdf or (self.MANUAL_REQUIRED and not manual_pdf):
            messagebox.showwarning(
                APP_TITLE,
                self.MISSING_PDF_MESSAGE,
                parent=self.window,
            )
            return
        try:
            validate_pdf_attachments(project_pdf, manual_pdf, supplemental_pdf, manual_required=self.MANUAL_REQUIRED)
        except MemorialAiError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        try:
            api_key = self._api_key()
        except KeyStoreError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        if not api_key:
            messagebox.showwarning(
                APP_TITLE,
                "Informe uma chave OpenAI, salve a chave neste computador ou configure OPENAI_API_KEY.",
                parent=self.window,
            )
            return
        typed_key = self.api_key_var.get().strip()
        if typed_key and self.save_key_var.get():
            try:
                save_openai_key(typed_key)
                self.api_key_var.set("")
                self._refresh_saved_key_status()
            except KeyStoreError as exc:
                messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
                return
        data = self._data()
        model = self.model_var.get().strip() or DEFAULT_MEMORIAL_AI_MODEL
        self.generated_pdf_bytes = None
        self.generated_pdf_name = ""
        self.generated_pdf_path = None
        self.running = True
        self._set_generation_buttons("disabled")
        self.status_var.set("Gerando PDF do memorial com OpenAI. PDFs grandes podem demorar alguns minutos...")

        def worker() -> None:
            try:
                text = generate_memorial_from_pdfs(
                    api_key=api_key,
                    model=model,
                    project_pdf=project_pdf,
                    manual_pdf=manual_pdf,
                    supplemental_pdf=supplemental_pdf,
                    data=data,
                    prompt_filename=self.PROMPT_FILENAME or "prompt_memorial_mezanino_empresa.md",
                    document_kind=self.DOCUMENT_KIND,
                    manual_required=self.MANUAL_REQUIRED,
                )
                with tempfile.TemporaryDirectory(prefix="doc_memorial_mezanino_") as temp_dir:
                    pdf_path = build_memorial_pdf_only(
                        temp_dir,
                        text,
                        data,
                        project_pdf=project_pdf,
                        final_pdf_name=self._generated_pdf_name(),
                    )
                    pdf_bytes = pdf_path.read_bytes()
                    pdf_name = pdf_path.name
                self.window.after(0, lambda: self._finish_generation(text, pdf_bytes, pdf_name, None))
            except Exception as exc:
                self.window.after(0, lambda exc=exc: self._finish_generation("", None, "", exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_generation(
        self,
        text: str,
        pdf_bytes: Optional[bytes],
        pdf_name: str,
        error: Optional[BaseException],
    ) -> None:
        if not self.window.winfo_exists():
            return
        self.running = False
        self._set_generation_buttons("normal")
        if error:
            message = str(error)
            if not isinstance(error, MemorialAiError):
                message = f"Falha ao gerar memorial: {error}"
            self.status_var.set(message)
            messagebox.showerror(APP_TITLE, message, parent=self.window)
            return
        self.preview.delete("1.0", END)
        self.preview.insert("1.0", text)
        self.generated_pdf_bytes = pdf_bytes
        self.generated_pdf_name = pdf_name or "memorial_mezanino.pdf"
        self._set_generation_buttons("normal")
        self.status_var.set("PDF pronto. Escolha a pasta e o nome para salvar.")
        self.save_generated_pdf()

    def save_generated_pdf(self) -> None:
        if not self.generated_pdf_bytes:
            messagebox.showwarning(APP_TITLE, "Ainda nao ha PDF pronto para salvar.", parent=self.window)
            return
        initial_dir = self.output_dir_var.get().strip() or str(app_descriptions_dir())
        try:
            Path(initial_dir).mkdir(parents=True, exist_ok=True)
        except Exception:
            initial_dir = str(app_descriptions_dir())
        destination = filedialog.asksaveasfilename(
            parent=self.window,
            title=f"Salvar {self.HEADER_TEXT} em PDF",
            initialdir=initial_dir,
            initialfile=self.generated_pdf_name or self._generated_pdf_name(),
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
        )
        if not destination:
            self.status_var.set("PDF pronto, mas o salvamento foi cancelado. Use 'Salvar PDF pronto' para escolher a pasta.")
            return
        try:
            path = Path(destination).resolve()
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(self.generated_pdf_bytes)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui salvar o PDF: {exc}", parent=self.window)
            return
        self.generated_pdf_path = path
        self.output_dir_var.set(str(path.parent))
        self.status_var.set(f"PDF salvo em: {path}")
        messagebox.showinfo(APP_TITLE, f"PDF salvo em:\n{path}", parent=self.window)

    def copy_preview(self, *, show_message: bool = True) -> None:
        text = self.preview.get("1.0", END).strip()
        if not text:
            if show_message:
                messagebox.showwarning(APP_TITLE, "Nao ha memorial para copiar.", parent=self.window)
            return
        self.parent.clipboard_clear()
        self.parent.clipboard_append(text)
        if show_message:
            messagebox.showinfo(APP_TITLE, "Memorial copiado para a area de transferencia.", parent=self.window)

    def close(self) -> None:
        if self.window.winfo_exists():
            self.window.destroy()


class MemorialCalculoWindow(CalculoMezaninoWindow):
    """Fill the company memorial calculation spreadsheet from project PDFs."""

    WINDOW_TITLE = "Memorial de Cálculo"
    HEADER_TEXT = "Memorial de Cálculo"
    PROJECT_DIALOG_TITLE = "Selecionar PDF do projeto/pre-detalhamento"
    SUPPORT_DIALOG_TITLE = "Selecionar PDF complementar/manual"
    OUTPUT_DIALOG_TITLE = "Escolher pasta para salvar a planilha preenchida"

    def __init__(self, parent: Tk) -> None:
        self.parent = parent
        self.window = tk.Toplevel(parent)
        self.window.title(self.WINDOW_TITLE)
        self.window.geometry("960x720")
        self.window.minsize(850, 620)
        self.window.configure(bg=DOC_BG)
        self.generated_workbook_path: Optional[Path] = None
        self.running = False

        default_output = app_descriptions_dir()
        default_output.mkdir(parents=True, exist_ok=True)

        self.pavilion_options = {
            PAVILION_MODELS[MODEL_2025]["label"]: MODEL_2025,
            PAVILION_MODELS[MODEL_GL]["label"]: MODEL_GL,
        }
        default_label = PAVILION_MODELS[MODEL_GL]["label"]
        self.api_key_var = StringVar(value="")
        self.save_key_var = BooleanVar(value=has_saved_openai_key())
        self.saved_key_status_var = StringVar(value=self._saved_key_status())
        self.model_var = StringVar(value=DEFAULT_MEMORIAL_AI_MODEL)
        self.output_dir_var = StringVar(value=str(default_output))
        self.project_pdf_var = StringVar(value="")
        self.support_pdf_var = StringVar(value="")
        self.template_path_var = StringVar(value="")
        self.pavilion_var = StringVar(value=default_label)
        self.status_var = StringVar(value="Escolha o tipo de memorial, a planilha base e o PDF do projeto.")

        try:
            self.template_path_var.set(str(memorial_template_path(MODEL_GL)))
        except Exception:
            pass

        header = ttk.Frame(self.window, padding=(12, 12, 12, 6))
        header.pack(fill=X)
        ttk.Label(header, text=self.HEADER_TEXT, style="Status.TLabel").pack(side=LEFT)
        self.generate_button = ttk.Button(
            header,
            text="Gerar planilha preenchida",
            command=self.generate_workbook,
            style="Primary.TButton",
        )
        self.generate_button.pack(side=RIGHT, padx=(0, 8))

        scroll = ScrollFrame(self.window)
        scroll.pack(fill=BOTH, expand=True, padx=12, pady=(0, 8))
        content = scroll.inner
        content.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(content, text="Chave OpenAI").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.api_key_var, show="*").grid(row=row, column=1, sticky="ew", pady=4)
        key_hint = (
            "Campo temporario. Se houver chave salva ou OPENAI_API_KEY, pode ficar vazio."
            if (has_saved_openai_key() or available_api_key())
            else "Cole a chave aqui, salve neste computador ou configure OPENAI_API_KEY."
        )
        ttk.Label(content, text=key_hint, style="Small.TLabel").grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        key_actions = ttk.Frame(content)
        key_actions.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Checkbutton(key_actions, text="Salvar/usar chave neste computador", variable=self.save_key_var).pack(side=LEFT)
        ttk.Button(key_actions, text="Salvar chave agora", command=self.save_key_now).pack(side=LEFT, padx=(8, 0))
        ttk.Button(key_actions, text="Apagar chave salva", command=self.clear_saved_key).pack(side=LEFT, padx=(8, 0))
        ttk.Label(key_actions, textvariable=self.saved_key_status_var, style="Small.TLabel").pack(side=LEFT, padx=(10, 0))
        row += 1

        ttk.Label(content, text="Tipo de memorial").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        pavilion_combo = ttk.Combobox(
            content,
            textvariable=self.pavilion_var,
            values=list(self.pavilion_options.keys()),
            state="readonly",
        )
        pavilion_combo.grid(row=row, column=1, sticky="ew", pady=4)
        row += 1

        ttk.Label(content, text="Planilha base").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.template_path_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(content, text="Escolher planilha", command=self.choose_template).grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        template_actions = ttk.Frame(content)
        template_actions.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Button(template_actions, text="Usar Memorial DOC.xlsm", command=lambda: self.use_internal_template(MODEL_GL)).pack(side=LEFT)
        ttk.Button(template_actions, text="Usar Memorial 2025.xlsx", command=lambda: self.use_internal_template(MODEL_2025)).pack(side=LEFT, padx=(8, 0))
        row += 1

        ttk.Label(content, text="Salvar em").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.output_dir_var).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(content, text="Escolher pasta", command=self.choose_output_dir).grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        pdf_box = ttk.LabelFrame(content, text="Arquivos de entrada", padding=8)
        pdf_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        pdf_box.columnconfigure(1, weight=1)

        ttk.Label(pdf_box, text="Projeto / pre-detalhamento PDF").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.project_pdf_var).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(pdf_box, text="Escolher", command=self.choose_project_pdf).grid(row=0, column=2, padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text="Manual / transferencia PDF opcional").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.support_pdf_var).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(pdf_box, text="Escolher", command=self.choose_support_pdf).grid(row=1, column=2, padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text="Modelo IA").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(pdf_box, textvariable=self.model_var).grid(row=2, column=1, sticky="ew", pady=4)
        ttk.Label(pdf_box, text="Pode ser alterado por DOC_RRT_MEMORIAL_MODEL.", style="Small.TLabel").grid(row=2, column=2, sticky="w", padx=(8, 0), pady=4)

        ttk.Label(pdf_box, text="Dados complementares opcionais").grid(row=3, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.extra_text = ScrolledText(pdf_box, height=5, wrap="word", font=("Segoe UI", 9))
        self.extra_text.grid(row=3, column=1, columnspan=2, sticky="ew", pady=4)
        row += 1

        ttk.Label(content, text="Previa dos dados extraidos").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.preview = ScrolledText(content, height=11, wrap="word", font=("Consolas", 9))
        self.preview.grid(row=row, column=1, columnspan=2, sticky="nsew", pady=4)
        row += 1

        action_row = ttk.Frame(content)
        action_row.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(6, 0))
        self.open_workbook_button = ttk.Button(action_row, text="Abrir planilha gerada", command=self.open_generated_workbook, state="disabled")
        self.open_workbook_button.pack(side=LEFT)
        ttk.Button(action_row, text="Copiar previa", command=self.copy_preview).pack(side=LEFT, padx=(8, 0))
        row += 1

        ttk.Label(
            content,
            text=(
                "Este fluxo gera uma planilha Excel preenchida no padrao escolhido. "
                "A IA extrai os dados dos PDFs; o programa local preenche a planilha e preserva formulas."
            ),
            style="Small.TLabel",
            wraplength=860,
        ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(10, 0))

        footer = ttk.Frame(self.window, padding=(12, 0, 12, 10))
        footer.pack(fill=X)
        ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel", wraplength=900).pack(side=LEFT, fill=X, expand=True)

        self.window.transient(parent)
        self.window.update_idletasks()
        width = self.window.winfo_width()
        height = self.window.winfo_height()
        x = max(parent.winfo_rootx() + (parent.winfo_width() - width) // 2, 0)
        y = max(parent.winfo_rooty() + (parent.winfo_height() - height) // 2, 0)
        self.window.geometry(f"{width}x{height}+{x}+{y}")
        self.window.lift()

    def _selected_model_key(self) -> str:
        return self.pavilion_options.get(self.pavilion_var.get(), MODEL_2025)

    def use_internal_template(self, model_key: str) -> None:
        try:
            path = memorial_template_path(model_key)
        except MemorialAiError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        self.template_path_var.set(str(path))
        for label, key in self.pavilion_options.items():
            if key == model_key:
                self.pavilion_var.set(label)
                break

    def choose_template(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title="Selecionar planilha modelo",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.template_path_var.set(selected)

    def choose_support_pdf(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title=self.SUPPORT_DIALOG_TITLE,
            filetypes=[("PDF", "*.pdf"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.support_pdf_var.set(selected)

    def _set_generation_buttons(self, state: str) -> None:
        self.generate_button.configure(state=state)
        ready = "normal" if state == "normal" and self.generated_workbook_path else "disabled"
        self.open_workbook_button.configure(state=ready)

    def generate_workbook(self) -> None:
        if self.running:
            return
        project_pdf = self.project_pdf_var.get().strip()
        template_path = self.template_path_var.get().strip()
        support_pdf = self.support_pdf_var.get().strip() or None
        output_dir = self.output_dir_var.get().strip()
        if not project_pdf:
            messagebox.showwarning(APP_TITLE, "Selecione o PDF do projeto/pre-detalhamento.", parent=self.window)
            return
        if not template_path:
            messagebox.showwarning(APP_TITLE, "Selecione a planilha base ou use um dos padroes internos.", parent=self.window)
            return
        if not output_dir:
            messagebox.showwarning(APP_TITLE, "Escolha a pasta para salvar a planilha preenchida.", parent=self.window)
            return
        try:
            validate_spreadsheet_template(template_path)
        except MemorialAiError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        try:
            api_key = self._api_key()
        except KeyStoreError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        if not api_key:
            messagebox.showwarning(
                APP_TITLE,
                "Informe uma chave OpenAI, salve a chave neste computador ou configure OPENAI_API_KEY.",
                parent=self.window,
            )
            return
        typed_key = self.api_key_var.get().strip()
        if typed_key and self.save_key_var.get():
            try:
                save_openai_key(typed_key)
                self.api_key_var.set("")
                self._refresh_saved_key_status()
            except KeyStoreError as exc:
                messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
                return
        self.generated_workbook_path = None
        self.running = True
        self._set_generation_buttons("disabled")
        self.status_var.set("Extraindo dados dos PDFs e preenchendo a planilha. Pode demorar alguns minutos...")
        self.preview.delete("1.0", END)

        selected_model = self._selected_model_key()
        model = self.model_var.get().strip() or DEFAULT_MEMORIAL_AI_MODEL
        extra_text = self.extra_text.get("1.0", END).strip()

        def worker() -> None:
            try:
                payload = generate_memorial_spreadsheet_payload(
                    api_key=api_key,
                    model=model,
                    project_pdf=project_pdf,
                    template_path=template_path,
                    pavilion_model=selected_model,
                    support_pdf=support_pdf,
                    extra_text=extra_text,
                )
                workbook_path = fill_memorial_workbook(
                    template_path=template_path,
                    payload=payload,
                    output_dir=output_dir,
                    pavilion_model=selected_model,
                )
                self.window.after(0, lambda: self._finish_generation(payload, workbook_path, None))
            except Exception as exc:
                self.window.after(0, lambda exc=exc: self._finish_generation({}, None, exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_generation(
        self,
        payload: Mapping[str, object],
        workbook_path: Optional[Path],
        error: Optional[BaseException],
    ) -> None:
        if not self.window.winfo_exists():
            return
        self.running = False
        self._set_generation_buttons("normal")
        if error:
            message = str(error)
            if not isinstance(error, MemorialAiError):
                message = f"Falha ao gerar planilha: {error}"
            self.status_var.set(message)
            messagebox.showerror(APP_TITLE, message, parent=self.window)
            return
        self.generated_workbook_path = workbook_path
        self.preview.delete("1.0", END)
        self.preview.insert("1.0", json.dumps(payload, ensure_ascii=False, indent=2))
        self._set_generation_buttons("normal")
        self.status_var.set(f"Planilha preenchida salva em: {workbook_path}")
        messagebox.showinfo(APP_TITLE, f"Planilha preenchida salva em:\n{workbook_path}", parent=self.window)

    def open_generated_workbook(self) -> None:
        if not self.generated_workbook_path or not self.generated_workbook_path.is_file():
            messagebox.showwarning(APP_TITLE, "Ainda nao ha planilha gerada para abrir.", parent=self.window)
            return
        try:
            os.startfile(str(self.generated_workbook_path))
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui abrir a planilha: {exc}", parent=self.window)

    def copy_preview(self, *, show_message: bool = True) -> None:
        text = self.preview.get("1.0", END).strip()
        if not text:
            if show_message:
                messagebox.showwarning(APP_TITLE, "Nao ha previa para copiar.", parent=self.window)
            return
        self.parent.clipboard_clear()
        self.parent.clipboard_append(text)
        if show_message:
            messagebox.showinfo(APP_TITLE, "Previa copiada para a area de transferencia.", parent=self.window)


class ProjetoCompletoWindow:
    """Generate the RRT description, updated RRT form, mezzanine PDF and memorial workbook together."""

    def __init__(self, gui: "RrtGui") -> None:
        self.gui = gui
        self.parent = gui.root
        self.window = tk.Toplevel(self.parent)
        self.window.title("Projeto Completo")
        self.window.geometry("980x760")
        self.window.minsize(880, 640)
        self.window.configure(bg=DOC_BG)
        self.window.protocol("WM_DELETE_WINDOW", self.close)
        self.attachment_paths: List[Path] = []
        self.running = False

        default_output = app_descriptions_dir()
        default_output.mkdir(parents=True, exist_ok=True)

        self.api_key_var = StringVar(value="")
        self.save_key_var = BooleanVar(value=has_saved_openai_key())
        self.saved_key_status_var = StringVar(value=self._saved_key_status())
        self.descritivo_model_var = StringVar(value=DEFAULT_DESCRITIVO_MODEL)
        self.memorial_model_var = StringVar(value=DEFAULT_MEMORIAL_AI_MODEL)
        self.output_dir_var = StringVar(value=str(default_output))
        self.form_docx_var = StringVar(value="")
        self.status_var = StringVar(value="Selecione o formulario RRT e os anexos do projeto.")

        self.desc_fields: Dict[str, StringVar] = {
            "cliente": StringVar(value=""),
            "evento": StringVar(value=""),
            "local": StringVar(value=""),
            "stand_identificacao": StringVar(value=""),
            "area_stand": StringVar(value=""),
            "area_mezanino": StringVar(value=""),
            "capacidade_mezanino": StringVar(value=""),
            "escopo": StringVar(value=""),
            "tipo_estrutura": StringVar(value=""),
            "uso_mezanino": StringVar(value=""),
            "observacoes": StringVar(value=""),
        }
        self.flags: Dict[str, BooleanVar] = {
            "autoportante": BooleanVar(value=True),
            "testeira_aerea": BooleanVar(value=False),
            "piso_elevado": BooleanVar(value=True),
            "piso_pavilhao": BooleanVar(value=False),
            "eletrica": BooleanVar(value=False),
            "acessibilidade": BooleanVar(value=False),
            "escada": BooleanVar(value=True),
            "guarda_corpo": BooleanVar(value=True),
            "estrutura_metalica": BooleanVar(value=True),
            "memorial_calculo": BooleanVar(value=False),
        }

        self.generate_mezanino_var = BooleanVar(value=True)
        self.generate_memorial_var = BooleanVar(value=True)
        self.mez_project_pdf_var = StringVar(value="")
        self.mez_manual_pdf_var = StringVar(value="")
        self.mez_supplemental_pdf_var = StringVar(value="")

        self.pavilion_options = {
            PAVILION_MODELS[MODEL_2025]["label"]: MODEL_2025,
            PAVILION_MODELS[MODEL_GL]["label"]: MODEL_GL,
        }
        default_pavilion = PAVILION_MODELS[MODEL_GL]["label"]
        self.mem_pavilion_var = StringVar(value=default_pavilion)
        self.mem_template_path_var = StringVar(value="")
        self.mem_project_pdf_var = StringVar(value="")
        self.mem_support_pdf_var = StringVar(value="")
        try:
            self.mem_template_path_var.set(str(memorial_template_path(MODEL_GL)))
        except Exception:
            pass

        header = ttk.Frame(self.window, padding=(12, 12, 12, 6))
        header.pack(fill=X)
        ttk.Label(header, text="Projeto Completo", style="Status.TLabel").pack(side=LEFT)
        self.generate_button = ttk.Button(header, text="Gerar tudo e validar RRT", command=self.generate_project, style="Primary.TButton")
        self.generate_button.pack(side=RIGHT)

        scroll = ScrollFrame(self.window)
        scroll.pack(fill=BOTH, expand=True, padx=12, pady=(0, 8))
        content = scroll.inner
        content.columnconfigure(1, weight=1)

        row = 0
        ttk.Label(content, text="Chave OpenAI").grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(content, textvariable=self.api_key_var, show="*").grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Label(content, text="Pode ficar vazio se a chave ja estiver salva.", style="Small.TLabel").grid(row=row, column=2, sticky="w", padx=(8, 0), pady=4)
        row += 1

        key_actions = ttk.Frame(content)
        key_actions.grid(row=row, column=1, columnspan=2, sticky="ew", pady=(0, 4))
        ttk.Checkbutton(key_actions, text="Salvar/usar chave neste computador", variable=self.save_key_var).pack(side=LEFT)
        ttk.Button(key_actions, text="Salvar chave agora", command=self.save_key_now).pack(side=LEFT, padx=(8, 0))
        ttk.Button(key_actions, text="Apagar chave salva", command=self.clear_saved_key).pack(side=LEFT, padx=(8, 0))
        ttk.Label(key_actions, textvariable=self.saved_key_status_var, style="Small.TLabel").pack(side=LEFT, padx=(10, 0))
        row += 1

        base_box = ttk.LabelFrame(content, text="Arquivos principais", padding=8)
        base_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        base_box.columnconfigure(1, weight=1)
        ttk.Label(base_box, text="Formulario RRT Word").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(base_box, textvariable=self.form_docx_var).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(base_box, text="Escolher", command=self.choose_form_docx).grid(row=0, column=2, padx=(8, 0), pady=4)
        ttk.Label(base_box, text="Pasta final do projeto").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(base_box, textvariable=self.output_dir_var).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(base_box, text="Escolher pasta", command=self.choose_output_dir).grid(row=1, column=2, padx=(8, 0), pady=4)
        row += 1

        desc_box = ttk.LabelFrame(content, text="Descritivo RRT", padding=8)
        desc_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        desc_box.columnconfigure(1, weight=1)
        ttk.Label(desc_box, text="Imagens/PDFs do stand").grid(row=0, column=0, sticky="nw", padx=(0, 8), pady=4)
        attachment_box = ttk.Frame(desc_box)
        attachment_box.grid(row=0, column=1, columnspan=2, sticky="ew", pady=4)
        attachment_box.columnconfigure(0, weight=1)
        self.attachment_listbox = tk.Listbox(attachment_box, height=5, font=("Segoe UI", 9))
        self.attachment_listbox.grid(row=0, column=0, sticky="ew")
        attachment_actions = ttk.Frame(attachment_box)
        attachment_actions.grid(row=0, column=1, sticky="n", padx=(8, 0))
        ttk.Button(attachment_actions, text="Adicionar", command=self.choose_attachments).pack(fill=X)
        ttk.Button(attachment_actions, text="Remover", command=self.remove_selected_attachments).pack(fill=X, pady=(6, 0))
        ttk.Button(attachment_actions, text="Limpar", command=self.clear_attachments).pack(fill=X, pady=(6, 0))
        ttk.Label(desc_box, text="Modelo descritivo").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(desc_box, textvariable=self.descritivo_model_var).grid(row=1, column=1, sticky="ew", pady=4)

        flags_box = ttk.LabelFrame(desc_box, text="Itens declarados", padding=8)
        flags_box.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(8, 0))
        for index, (key, label) in enumerate(
            [
                ("autoportante", "Autoportante"),
                ("testeira_aerea", "Testeira aérea"),
                ("piso_elevado", "Piso elevado"),
                ("piso_pavilhao", "Piso pavilhão"),
                ("eletrica", "Elétrica"),
                ("acessibilidade", "Acessibilidade"),
                ("escada", "Escada"),
                ("guarda_corpo", "Guarda-corpo"),
                ("estrutura_metalica", "Estrutura metálica/mista"),
                ("memorial_calculo", "Memorial de cálculo disponível"),
            ]
        ):
            ttk.Checkbutton(flags_box, text=label, variable=self.flags[key]).grid(
                row=index // 3,
                column=index % 3,
                sticky="w",
                padx=(0, 18),
                pady=3,
            )
        row += 1

        mezanino_box = ttk.LabelFrame(content, text="Cálculo Mezanino", padding=8)
        mezanino_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        mezanino_box.columnconfigure(1, weight=1)
        ttk.Checkbutton(mezanino_box, text="Gerar PDF do cálculo de mezanino", variable=self.generate_mezanino_var).grid(row=0, column=0, columnspan=3, sticky="w")
        self._file_row(mezanino_box, 1, "Projeto técnico/3D PDF", self.mez_project_pdf_var, self.choose_mez_project_pdf)
        self._file_row(mezanino_box, 2, "Manual expositor/local PDF", self.mez_manual_pdf_var, self.choose_mez_manual_pdf)
        self._file_row(mezanino_box, 3, "Complementar PDF opcional", self.mez_supplemental_pdf_var, self.choose_mez_supplemental_pdf)
        ttk.Label(mezanino_box, text="Dados complementares opcionais").grid(row=4, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.mez_extra_text = ScrolledText(mezanino_box, height=4, wrap="word", font=("Segoe UI", 9))
        self.mez_extra_text.grid(row=4, column=1, columnspan=2, sticky="ew", pady=4)
        row += 1

        memorial_box = ttk.LabelFrame(content, text="Memorial de Cálculo", padding=8)
        memorial_box.grid(row=row, column=0, columnspan=3, sticky="ew", pady=(8, 6))
        memorial_box.columnconfigure(1, weight=1)
        ttk.Checkbutton(memorial_box, text="Gerar planilha do memorial de cálculo", variable=self.generate_memorial_var).grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(memorial_box, text="Tipo de memorial").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Combobox(memorial_box, textvariable=self.mem_pavilion_var, values=list(self.pavilion_options.keys()), state="readonly").grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(memorial_box, text="Usar PDFs do mezanino", command=self.use_mezanino_pdfs_for_memorial).grid(row=1, column=2, padx=(8, 0), pady=4)
        self._file_row(memorial_box, 2, "Planilha base", self.mem_template_path_var, self.choose_mem_template, filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        self._file_row(memorial_box, 3, "Projeto/pre-detalhamento PDF", self.mem_project_pdf_var, self.choose_mem_project_pdf)
        self._file_row(memorial_box, 4, "Manual/complementar PDF opcional", self.mem_support_pdf_var, self.choose_mem_support_pdf)
        ttk.Label(memorial_box, text="Modelo IA memorial").grid(row=5, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(memorial_box, textvariable=self.memorial_model_var).grid(row=5, column=1, sticky="ew", pady=4)
        ttk.Label(memorial_box, text="Dados complementares opcionais").grid(row=6, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.mem_extra_text = ScrolledText(memorial_box, height=4, wrap="word", font=("Segoe UI", 9))
        self.mem_extra_text.grid(row=6, column=1, columnspan=2, sticky="ew", pady=4)
        row += 1

        ttk.Label(content, text="Resumo").grid(row=row, column=0, sticky="nw", padx=(0, 8), pady=4)
        self.preview = ScrolledText(content, height=8, wrap="word", font=("Consolas", 9))
        self.preview.grid(row=row, column=1, columnspan=2, sticky="nsew", pady=4)
        row += 1

        ttk.Label(
            content,
            text=(
                "O Word original nao e alterado. O programa cria uma copia com o descritivo, gera os arquivos finais "
                "na pasta do projeto e adiciona o Word novo ao lote para validacao."
            ),
            style="Small.TLabel",
            wraplength=900,
        ).grid(row=row, column=0, columnspan=3, sticky="w", pady=(10, 0))

        footer = ttk.Frame(self.window, padding=(12, 0, 12, 10))
        footer.pack(fill=X)
        ttk.Label(footer, textvariable=self.status_var, style="Status.TLabel", wraplength=920).pack(side=LEFT, fill=X, expand=True)
        self.window.transient(self.parent)
        self.window.lift()

    @staticmethod
    def _safe_stem(value: str) -> str:
        cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(value or "").strip()).strip("._-")
        return cleaned[:80] or "projeto"

    def _file_row(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: StringVar,
        command,
        *,
        filetypes: Optional[List[Tuple[str, str]]] = None,
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(parent, textvariable=variable).grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(parent, text="Escolher", command=command).grid(row=row, column=2, padx=(8, 0), pady=4)

    def _saved_key_status(self) -> str:
        if has_saved_openai_key():
            return "Chave salva localmente."
        if available_api_key():
            return "OPENAI_API_KEY detectada."
        return "Nenhuma chave salva."

    def _refresh_saved_key_status(self) -> None:
        self.saved_key_status_var.set(self._saved_key_status())

    def _api_key(self) -> str:
        typed = self.api_key_var.get().strip()
        if typed:
            return typed
        env_key = available_api_key()
        if env_key:
            return env_key
        if self.save_key_var.get() and has_saved_openai_key():
            return load_openai_key()
        return ""

    def save_key_now(self) -> None:
        key = self.api_key_var.get().strip()
        if not key:
            messagebox.showwarning(APP_TITLE, "Cole a chave OpenAI no campo antes de salvar.", parent=self.window)
            return
        try:
            save_openai_key(key)
        except KeyStoreError as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return
        self.save_key_var.set(True)
        self.api_key_var.set("")
        self._refresh_saved_key_status()
        messagebox.showinfo(APP_TITLE, "Chave OpenAI salva neste usuario do Windows.", parent=self.window)

    def clear_saved_key(self) -> None:
        if not has_saved_openai_key():
            self._refresh_saved_key_status()
            return
        if not messagebox.askyesno(APP_TITLE, "Apagar a chave OpenAI salva neste computador?", parent=self.window):
            return
        try:
            clear_openai_key()
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui apagar a chave: {exc}", parent=self.window)
            return
        self.save_key_var.set(False)
        self._refresh_saved_key_status()

    def choose_form_docx(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title="Selecionar formulario RRT Word",
            filetypes=[("Formulario Word", "*.docx"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.form_docx_var.set(selected)

    def choose_output_dir(self) -> None:
        selected = filedialog.askdirectory(parent=self.window, title="Escolher pasta base do projeto completo")
        if selected:
            self.output_dir_var.set(selected)

    def choose_attachments(self) -> None:
        selected = filedialog.askopenfilenames(
            parent=self.window,
            title="Selecionar imagens ou PDFs do stand",
            filetypes=[
                ("Imagens e PDFs", "*.jpg *.jpeg *.png *.webp *.pdf"),
                ("Imagens", "*.jpg *.jpeg *.png *.webp"),
                ("PDF", "*.pdf"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not selected:
            return
        existing = {str(path).lower() for path in self.attachment_paths}
        for item in selected:
            path = Path(item).resolve()
            key = str(path).lower()
            if key not in existing:
                self.attachment_paths.append(path)
                existing.add(key)
        self._refresh_attachments()

    def remove_selected_attachments(self) -> None:
        for index in reversed(list(self.attachment_listbox.curselection())):
            if 0 <= index < len(self.attachment_paths):
                self.attachment_paths.pop(index)
        self._refresh_attachments()

    def clear_attachments(self) -> None:
        self.attachment_paths = []
        self._refresh_attachments()

    def _refresh_attachments(self) -> None:
        self.attachment_listbox.delete(0, END)
        for path in self.attachment_paths:
            self.attachment_listbox.insert(END, str(path))
        self.status_var.set(f"{len(self.attachment_paths)} anexo(s) do stand selecionado(s).")

    def _choose_pdf(self, title: str, variable: StringVar) -> None:
        selected = filedialog.askopenfilename(parent=self.window, title=title, filetypes=[("PDF", "*.pdf"), ("Todos os arquivos", "*.*")])
        if selected:
            variable.set(selected)

    def choose_mez_project_pdf(self) -> None:
        self._choose_pdf("Selecionar PDF do projeto tecnico/3D", self.mez_project_pdf_var)

    def choose_mez_manual_pdf(self) -> None:
        self._choose_pdf("Selecionar PDF do manual do expositor/local", self.mez_manual_pdf_var)

    def choose_mez_supplemental_pdf(self) -> None:
        self._choose_pdf("Selecionar PDF complementar do calculo de mezanino", self.mez_supplemental_pdf_var)

    def choose_mem_project_pdf(self) -> None:
        self._choose_pdf("Selecionar PDF do projeto/pre-detalhamento do memorial", self.mem_project_pdf_var)

    def choose_mem_support_pdf(self) -> None:
        self._choose_pdf("Selecionar PDF complementar/manual do memorial", self.mem_support_pdf_var)

    def choose_mem_template(self) -> None:
        selected = filedialog.askopenfilename(
            parent=self.window,
            title="Selecionar planilha base do memorial",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
        )
        if selected:
            self.mem_template_path_var.set(selected)

    def use_mezanino_pdfs_for_memorial(self) -> None:
        self.mem_project_pdf_var.set(self.mez_project_pdf_var.get())
        support = self.mez_supplemental_pdf_var.get().strip() or self.mez_manual_pdf_var.get().strip()
        self.mem_support_pdf_var.set(support)

    def _selected_memorial_model_key(self) -> str:
        return self.pavilion_options.get(self.mem_pavilion_var.get(), MODEL_GL)

    def _descritivo_data(self) -> dict:
        data = {key: variable.get().strip() for key, variable in self.desc_fields.items()}
        for key, variable in self.flags.items():
            data[key] = bool(variable.get())
        if self.generate_memorial_var.get():
            data["memorial_calculo"] = True
        return data

    def _set_running(self, running: bool, status: str) -> None:
        self.running = running
        self.status_var.set(status)
        state = "disabled" if running else "normal"
        self.generate_button.configure(state=state)

    def _validate_inputs(self) -> tuple[str, str, str]:
        form_docx = self.form_docx_var.get().strip()
        output_dir = self.output_dir_var.get().strip()
        if not form_docx:
            raise ValueError("Selecione o formulario RRT Word.")
        if Path(form_docx).suffix.lower() != ".docx":
            raise ValueError("O formulario RRT deve ser um arquivo .docx.")
        if not output_dir:
            raise ValueError("Escolha a pasta base onde o projeto completo sera salvo.")
        if not self.attachment_paths:
            raise ValueError("Selecione imagens ou PDFs do stand para gerar o descritivo RRT.")
        if self.generate_mezanino_var.get():
            validate_pdf_attachments(
                self.mez_project_pdf_var.get().strip(),
                self.mez_manual_pdf_var.get().strip(),
                self.mez_supplemental_pdf_var.get().strip() or None,
                manual_required=True,
            )
        if self.generate_memorial_var.get():
            if not self.mem_project_pdf_var.get().strip():
                raise ValueError("Selecione o PDF do projeto/pre-detalhamento para o memorial de calculo.")
            validate_spreadsheet_template(self.mem_template_path_var.get().strip())
            validate_pdf_attachments(
                self.mem_project_pdf_var.get().strip(),
                self.mem_support_pdf_var.get().strip() or None,
                None,
                manual_required=False,
            )
        api_key = self._api_key()
        if not api_key:
            raise ValueError("Informe uma chave OpenAI, salve a chave neste computador ou configure OPENAI_API_KEY.")
        return form_docx, output_dir, api_key

    def generate_project(self) -> None:
        if self.running:
            return
        try:
            form_docx, output_root, api_key = self._validate_inputs()
        except (ValueError, KeyStoreError, MemorialAiError, DescritivoError) as exc:
            messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
            return

        typed_key = self.api_key_var.get().strip()
        if typed_key and self.save_key_var.get():
            try:
                save_openai_key(typed_key)
                self.api_key_var.set("")
                self._refresh_saved_key_status()
            except KeyStoreError as exc:
                messagebox.showerror(APP_TITLE, str(exc), parent=self.window)
                return

        self.preview.delete("1.0", END)
        self._set_running(True, "Gerando projeto completo. Este processo pode demorar alguns minutos...")
        form_path = Path(form_docx).resolve()
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        project_dir = Path(output_root).resolve() / f"projeto_completo_{self._safe_stem(form_path.stem)}_{stamp}"
        attachments = list(self.attachment_paths)
        desc_data = self._descritivo_data()
        desc_model = self.descritivo_model_var.get().strip() or DEFAULT_DESCRITIVO_MODEL
        do_mezanino = bool(self.generate_mezanino_var.get())
        do_memorial = bool(self.generate_memorial_var.get())
        ai_model = self.memorial_model_var.get().strip() or DEFAULT_MEMORIAL_AI_MODEL
        mez_project_pdf = self.mez_project_pdf_var.get().strip()
        mez_manual_pdf = self.mez_manual_pdf_var.get().strip()
        mez_supplemental_pdf = self.mez_supplemental_pdf_var.get().strip() or None
        mez_extra = self.mez_extra_text.get("1.0", END).strip()
        mem_model_key = self._selected_memorial_model_key()
        mem_project_pdf = self.mem_project_pdf_var.get().strip()
        mem_support_pdf = self.mem_support_pdf_var.get().strip() or None
        mem_template_path = self.mem_template_path_var.get().strip()
        mem_extra = self.mem_extra_text.get("1.0", END).strip()

        def worker() -> None:
            try:
                project_dir.mkdir(parents=True, exist_ok=True)
                outputs: Dict[str, object] = {
                    "pasta_projeto": str(project_dir),
                    "formulario_original": str(form_path),
                }
                description = generate_descritivo(
                    api_key=api_key,
                    model=desc_model,
                    attachment_paths=attachments,
                    data=desc_data,
                )
                descritivo_txt = write_descritivo_txt(project_dir, description, desc_data)
                updated_form = fill_description_in_form(form_path, description, project_dir, timestamp=stamp)
                outputs["descritivo_txt"] = str(descritivo_txt)
                outputs["formulario_rrt_com_descritivo"] = str(updated_form)

                if do_mezanino:
                    mez_data = {
                        "dados_complementares": mez_extra,
                        "descritivo_pdf_nome": Path(mez_supplemental_pdf).name if mez_supplemental_pdf else "",
                        "modo_saida": "AUTO",
                    }
                    mez_text = generate_memorial_from_pdfs(
                        api_key=api_key,
                        model=ai_model,
                        project_pdf=mez_project_pdf,
                        manual_pdf=mez_manual_pdf,
                        supplemental_pdf=mez_supplemental_pdf,
                        data=mez_data,
                        prompt_filename="prompt_memorial_mezanino_empresa.md",
                        document_kind="calculo do mezanino",
                        manual_required=True,
                    )
                    with tempfile.TemporaryDirectory(prefix="doc_projeto_mezanino_") as temp_dir:
                        temp_pdf = build_memorial_pdf_only(
                            temp_dir,
                            mez_text,
                            mez_data,
                            project_pdf=mez_project_pdf,
                            final_pdf_name=f"calculo_mezanino_{stamp}.pdf",
                        )
                        final_pdf = project_dir / temp_pdf.name
                        final_pdf.write_bytes(temp_pdf.read_bytes())
                    outputs["calculo_mezanino_pdf"] = str(final_pdf)

                if do_memorial:
                    payload = generate_memorial_spreadsheet_payload(
                        api_key=api_key,
                        model=ai_model,
                        project_pdf=mem_project_pdf,
                        template_path=mem_template_path,
                        pavilion_model=mem_model_key,
                        support_pdf=mem_support_pdf,
                        extra_text=mem_extra,
                    )
                    workbook = fill_memorial_workbook(
                        template_path=mem_template_path,
                        payload=payload,
                        output_dir=project_dir,
                        pavilion_model=mem_model_key,
                    )
                    outputs["memorial_calculo_planilha"] = str(workbook)

                summary_path = project_dir / f"resumo_projeto_completo_{stamp}.json"
                summary_path.write_text(json.dumps(outputs, ensure_ascii=False, indent=2), encoding="utf-8")
                outputs["resumo_json"] = str(summary_path)
                self.window.after(0, lambda: self._finish_generation(outputs, None))
            except Exception as exc:
                self.window.after(0, lambda exc=exc: self._finish_generation({}, exc))

        threading.Thread(target=worker, daemon=True).start()

    def _finish_generation(self, outputs: Mapping[str, object], error: Optional[BaseException]) -> None:
        if not self.window.winfo_exists():
            return
        self._set_running(False, "Projeto completo finalizado." if not error else "Falha ao gerar projeto completo.")
        if error:
            message = str(error)
            if not isinstance(error, (DescritivoError, MemorialAiError, RrtFormUpdateError)):
                message = f"Falha ao gerar projeto completo: {error}"
            self.preview.delete("1.0", END)
            self.preview.insert("1.0", message)
            messagebox.showerror(APP_TITLE, message, parent=self.window)
            return

        summary = json.dumps(outputs, ensure_ascii=False, indent=2)
        self.preview.delete("1.0", END)
        self.preview.insert("1.0", summary)
        updated = Path(str(outputs.get("formulario_rrt_com_descritivo", "") or ""))
        if updated.is_file():
            try:
                self.gui._create_state_backup("antes_adicionar_projeto_completo")
                add_sources(self.gui.input_dir, [updated], source_kind="project_complete")
                self.gui.pending_activity_state_by_origin = self.gui._capture_activity_state_by_origin()
                self.gui.batch_items = load_batch(self.gui.input_dir)
                self.gui.files = [self.gui.input_dir / item.internal_filename for item in self.gui.batch_items]
                self.gui._reset_loaded_forms(preserve_pending=True)
                self.gui.refresh_file_list()
                self.gui.append_log(f"\nProjeto completo gerado em: {outputs.get('pasta_projeto')}\n")
                self.gui.append_log(f"Formulario com descritivo adicionado ao lote: {updated}\n")
                self.gui.status_var.set("Projeto completo gerado. Validando formulario com descritivo...")
                self.gui.run_worker(validate=True)
            except Exception as exc:
                messagebox.showwarning(
                    APP_TITLE,
                    f"Arquivos gerados, mas nao consegui adicionar o Word ao lote:\n{exc}",
                    parent=self.window,
                )
                return
        messagebox.showinfo(
            APP_TITLE,
            "Projeto completo gerado. O Word com descritivo foi adicionado ao lote para validacao.",
            parent=self.window,
        )

    def close(self) -> None:
        if self.running:
            if not messagebox.askyesno(APP_TITLE, "Fechar a janela enquanto o projeto esta gerando?", parent=self.window):
                return
        if self.window.winfo_exists():
            self.window.destroy()
        self.gui.projeto_completo_window = None


class SafeRetificationWindow:
    """Safe retification workbench with explicit confirmation before real submission."""

    TRUSTED_TXT_ORIGINS = {
        "emissao_portal_siccau",
        "editor_siccau",
        "retificacao_editor_siccau",
    }

    def __init__(self, gui: "RrtGui") -> None:
        self.gui = gui
        self.snapshot: Dict[str, object] = {}
        self.imported_record: Dict[str, object] = {}
        self.activity_state: Dict[str, Dict[str, Dict[str, object]]] = {"projeto": {}, "execucao": {}}
        self.activity_rows: Dict[str, List[ActivityRow]] = {"projeto": [], "execucao": []}
        self.description: Optional[tk.Text] = None
        self.justification: Optional[tk.Text] = None
        self.diff_text: Optional[tk.Text] = None

        self.window = tk.Toplevel(gui.root)
        self.window.title("Retificar RRT")
        self.window.geometry("920x760")
        self.window.minsize(760, 600)
        self.window.configure(bg=DOC_BG)

        header = ttk.Frame(self.window, padding=10)
        header.pack(fill=X)
        ttk.Label(header, text="Retificar RRT com seguranca", style="Status.TLabel").grid(row=0, column=0, columnspan=4, sticky="w")
        ttk.Label(header, text="Numero da RRT").grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.number_var = StringVar()
        ttk.Entry(header, textvariable=self.number_var, width=24).grid(row=1, column=1, sticky="ew", padx=(8, 0), pady=(10, 0))
        self.number_var.trace_add("write", lambda *_: self._refresh_diff())
        ttk.Button(header, text="Inspecionar editor", command=self.inspect_editor).grid(row=1, column=2, padx=(8, 0), pady=(10, 0))
        ttk.Button(header, text="Escolher ficha TXT", command=self.choose_record).grid(row=1, column=3, padx=(8, 0), pady=(10, 0))
        header.columnconfigure(1, weight=1)

        folder_row = ttk.Frame(self.window, padding=(10, 0, 10, 8))
        folder_row.pack(fill=X)
        ttk.Label(folder_row, text="Pasta opcional do cliente").pack(side=LEFT)
        self.client_folder_var = StringVar()
        ttk.Entry(folder_row, textvariable=self.client_folder_var).pack(side=LEFT, fill=X, expand=True, padx=(8, 0))
        ttk.Button(folder_row, text="Escolher", command=self.choose_client_folder).pack(side=LEFT, padx=(8, 0))

        self.status_var = StringVar(value="Importe uma ficha TXT ou inspecione uma RRT antes de preparar alteracoes.")
        ttk.Label(self.window, textvariable=self.status_var, style="Small.TLabel").pack(fill=X, padx=10, pady=(0, 6))
        self.scroll = ScrollFrame(self.window)
        self.scroll.pack(fill=BOTH, expand=True, padx=10)
        self.form = self.scroll.inner
        self.form.columnconfigure(0, weight=1)

        footer = ttk.Frame(self.window, padding=10)
        footer.pack(fill=X)
        ttk.Label(
            footer,
            text="A retificacao real exige base confiavel, justificativa e confirmacao digitada.",
            style="Small.TLabel",
        ).pack(side=LEFT)
        self.save_button = ttk.Button(footer, text="Salvar rascunho local", command=self.save_draft, state="disabled")
        self.save_button.pack(side=RIGHT)
        self.execute_real_button = ttk.Button(
            footer,
            text="Executar retificacao real",
            command=self.execute_real,
            state="disabled",
            style="Accent.TButton",
        )
        self.execute_real_button.pack(side=RIGHT, padx=(0, 8))
        self.test_before_submit_button = ttk.Button(
            footer,
            text="Testar sem enviar",
            command=self.test_before_submit,
            state="disabled",
        )
        self.test_before_submit_button.pack(side=RIGHT, padx=(0, 8))
        self.window.protocol("WM_DELETE_WINDOW", self.close)

    def choose_client_folder(self) -> None:
        selected = filedialog.askdirectory(title="Escolha a pasta do cliente")
        if selected:
            self.client_folder_var.set(selected)

    def _trusted_record_source(self) -> str:
        if str(self.imported_record.get("completude", "")).strip().lower() != "completa":
            return ""
        if not bool(self.imported_record.get("gerado_por_doc_rrt_assistente", False)):
            return ""
        origin = str(self.imported_record.get("origem_dados", "")).strip().lower()
        if origin not in self.TRUSTED_TXT_ORIGINS:
            return ""
        if origin == "emissao_portal_siccau":
            return "txt_emitido_pelo_programa"
        return "txt_editor_siccau"

    def _has_live_snapshot(self) -> bool:
        return str(self.snapshot.get("completude", "")).strip().lower() == "completa"

    def _baseline_number(self) -> str:
        return str(
            self.snapshot.get("numero_rrt", "")
            or self.imported_record.get("numero_rrt", "")
            or ""
        ).strip()

    def _number_matches_baseline(self) -> bool:
        typed = self.number_var.get().strip()
        baseline = self._baseline_number()
        return bool(typed and baseline and typed == baseline)

    def inspect_editor(self) -> None:
        numero = self.number_var.get().strip()
        if not numero:
            messagebox.showwarning(APP_TITLE, "Informe o numero da RRT.")
            return
        if not messagebox.askyesno(
            APP_TITLE,
            "A inspeção vai entrar no editor de retificação apenas para ler atividades e descrição, "
            "salvar ficha TXT e cancelar/sair sem enviar a retificação.\n\nContinuar?",
        ):
            return
        self.gui.run_retification_inspection(numero)

    def choose_record(self) -> None:
        selected = filedialog.askopenfilename(
            title="Escolha uma ficha TXT de RRT",
            filetypes=[("Ficha TXT de RRT", "*.txt"), ("Todos os arquivos", "*.*")],
        )
        if not selected:
            return
        try:
            self.import_record(parse_record(selected))
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui ler a ficha TXT:\n{exc}")

    def import_record_path(self, path: str | Path) -> None:
        try:
            self.import_record(parse_record(path))
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui ler a ficha TXT:\n{exc}")

    def import_record(self, record: Mapping[str, object]) -> None:
        self.snapshot = {}
        self.imported_record = dict(record)
        numero = str(record.get("numero_rrt", "")).strip()
        if numero:
            self.number_var.set(numero)
        original = Path(str(record.get("formulario_original", "") or ""))
        if str(original) and original.parent != Path("."):
            self.client_folder_var.set(str(original.parent))
        self._render_local_editor()
        if self._trusted_record_source():
            self.status_var.set("Ficha completa importada. Edite, informe justificativa e execute.")
        elif str(record.get("completude", "")).strip().lower() == "completa":
            self.status_var.set("Ficha completa importada, mas a origem nao foi reconhecida como confiavel. Use Inspecionar editor.")
        else:
            self.status_var.set("Ficha parcial importada. Use Inspecionar editor para ler atividades e descritivo do SICCAU.")

    def prefill(self, numero_rrt: str = "", record_path: str = "") -> None:
        if numero_rrt:
            self.number_var.set(str(numero_rrt))
        if record_path and Path(record_path).is_file():
            self.import_record_path(record_path)

    def _empty_activity_state(self) -> Dict[str, Dict[str, Dict[str, object]]]:
        state: Dict[str, Dict[str, Dict[str, object]]] = {"projeto": {}, "execucao": {}}
        for prefix in ("projeto", "execucao"):
            for entry in activity_slots(entries_for_prefix(prefix, base_dir=self.gui.base_dir)):
                code = str(entry.get("code", ""))
                occurrence = int(entry.get("occurrence", 1) or 1)
                slot_id = str(entry.get("slot_id", "") or activity_slot_id(code, occurrence))
                state[prefix][slot_id] = {
                    "code": code,
                    "occurrence": occurrence,
                    "max_occurrences": int(entry.get("max_occurrences", 1) or 1),
                    "label": str(entry.get("label", "")),
                    "selected": False,
                    "quantity": "",
                    "unit": str(entry.get("default_unit", "") or "m²"),
                }
        return state

    def _load_record_activity_state(self) -> None:
        self.activity_state = self._empty_activity_state()
        activities = self.imported_record.get("atividades", [])
        if not isinstance(activities, list):
            activities = []
        used: Dict[tuple[str, str], int] = {}
        for raw in activities:
            if not isinstance(raw, Mapping):
                continue
            prefix = str(raw.get("grupo", "")).strip().lower()
            code = str(raw.get("codigo", "")).strip()
            if prefix not in self.activity_state or not code:
                continue
            occurrence = used.get((prefix, code), 0) + 1
            used[(prefix, code)] = occurrence
            slot_id = activity_slot_id(code, occurrence)
            self.activity_state[prefix].setdefault(
                slot_id,
                {
                    "code": code,
                    "occurrence": occurrence,
                    "max_occurrences": max(activity_occurrences(code), occurrence),
                    "label": f"Atividade {code}",
                    "selected": False,
                    "quantity": "",
                    "unit": "m²",
                },
            )
            self.activity_state[prefix][slot_id].update(
                {
                    "code": code,
                    "occurrence": occurrence,
                    "max_occurrences": max(activity_occurrences(code), occurrence),
                    "selected": True,
                    "quantity": str(raw.get("quantidade", "")),
                    "unit": str(raw.get("unidade", "") or "m²"),
                }
            )

    def _render_local_editor(self) -> None:
        for child in self.form.winfo_children():
            child.destroy()
        self._load_record_activity_state()
        self.activity_rows = {"projeto": [], "execucao": []}
        row = 0
        numero = self.snapshot.get("numero_rrt", "") or self.imported_record.get("numero_rrt", "")
        modalidade = self.snapshot.get("modalidade", "") or self.imported_record.get("modalidade", "")
        ttk.Label(
            self.form,
            text=f"RRT {numero or '(nao informada)'} | Modalidade: {modalidade or 'nao identificada'}",
            style="Status.TLabel",
            wraplength=840,
        ).grid(row=row, column=0, sticky="w", pady=(0, 6))
        row += 1
        if self._trusted_record_source():
            guidance = "Ficha TXT completa do programa. Edite, informe justificativa e execute; o worker conferira o SICCAU antes do envio."
        elif self._has_live_snapshot():
            guidance = "Editor inspecionado. Edite, informe justificativa e execute."
        else:
            guidance = "Use Inspecionar editor para RRT feita fora do programa, ou escolha uma ficha TXT completa gerada pelo programa."
        ttk.Label(
            self.form,
            text=guidance,
            foreground=DOC_WARN,
            wraplength=840,
        ).grid(row=row, column=0, sticky="w", pady=(0, 8))
        row += 1
        units = list(self.gui.catalog.get("units", DEFAULT_UNITS) or DEFAULT_UNITS)
        for prefix, title in (("projeto", "Projeto"), ("execucao", "Execucao")):
            group = ttk.LabelFrame(self.form, text=title, padding=6)
            group.grid(row=row, column=0, sticky="ew", pady=(0, 8))
            group.columnconfigure(1, weight=1)
            for index, slot_id in enumerate(self.activity_state[prefix]):
                activity_row = ActivityRow(group, prefix, slot_id, self.activity_state[prefix][slot_id], units, index, self._refresh_diff)
                self.activity_rows[prefix].append(activity_row)
            row += 1
        ttk.Label(self.form, text="Descricao do servico").grid(row=row, column=0, sticky="w")
        row += 1
        self.description = tk.Text(self.form, height=6, wrap="word", font=("Segoe UI", 9))
        self.description.grid(row=row, column=0, sticky="ew", pady=(0, 8))
        self.description.insert("1.0", str(self.imported_record.get("descricao_servico", "") or ""))
        self.description.bind("<KeyRelease>", lambda _event: self._refresh_diff())
        row += 1
        ttk.Label(self.form, text="Justificativa obrigatoria para uma futura retificacao real").grid(row=row, column=0, sticky="w")
        row += 1
        self.justification = tk.Text(self.form, height=4, wrap="word", font=("Segoe UI", 9))
        self.justification.grid(row=row, column=0, sticky="ew", pady=(0, 8))
        self.justification.bind("<KeyRelease>", lambda _event: self._refresh_diff())
        row += 1
        ttk.Label(self.form, text="Comparativo local antes -> depois").grid(row=row, column=0, sticky="w")
        row += 1
        self.diff_text = tk.Text(self.form, height=9, wrap="word", font=("Consolas", 9), state="disabled")
        self.diff_text.grid(row=row, column=0, sticky="ew")
        self._refresh_diff()

    @staticmethod
    def _indexed_activities(items: object) -> Dict[tuple[str, str, int], Mapping[str, object]]:
        indexed: Dict[tuple[str, str, int], Mapping[str, object]] = {}
        if not isinstance(items, list):
            return indexed
        used: Dict[tuple[str, str], int] = {}
        for item in items:
            if not isinstance(item, Mapping):
                continue
            prefix = str(item.get("grupo", ""))
            code = str(item.get("codigo", ""))
            base = (prefix, code)
            occurrence = used.get(base, 0) + 1
            used[base] = occurrence
            indexed[(prefix, code, occurrence)] = item
        return indexed

    def _desired_activities(self) -> List[Dict[str, str]]:
        result: List[Dict[str, str]] = []
        for prefix in ("projeto", "execucao"):
            for state in self.activity_state.get(prefix, {}).values():
                if bool(state.get("selected", False)):
                    result.append(
                        {
                            "grupo": prefix,
                            "codigo": str(state.get("code", "")),
                            "quantidade": str(state.get("quantity", "")).strip(),
                            "unidade": str(state.get("unit", "")).strip(),
                        }
                    )
        return result

    def _diff_lines(self) -> List[str]:
        raw_before = self.imported_record.get("atividades", [])
        before = self._indexed_activities(raw_before)
        after = self._indexed_activities(self._desired_activities())
        lines: List[str] = []
        for key in sorted(set(before) | set(after)):
            display = f"{key[0]} {key[1]} #{key[2]}"
            if key not in before:
                item = after[key]
                lines.append(f"+ {display} | {item.get('quantidade', '')} {item.get('unidade', '')}")
            elif key not in after:
                lines.append(f"- {display}")
            else:
                old = before[key]
                new = after[key]
                old_value = f"{old.get('quantidade', '')} {old.get('unidade', '')}".strip()
                new_value = f"{new.get('quantidade', '')} {new.get('unidade', '')}".strip()
                if old_value != new_value:
                    lines.append(f"~ {display} | {old_value} -> {new_value}")
        old_description = str(self.imported_record.get("descricao_servico", "") or "").strip()
        new_description = self.description.get("1.0", END).strip() if self.description else ""
        if old_description != new_description:
            lines.append("~ descricao_servico alterada")
        return lines

    def _refresh_diff(self) -> None:
        lines = self._diff_lines()
        if self.diff_text:
            self.diff_text.configure(state="normal")
            self.diff_text.delete("1.0", END)
            self.diff_text.insert("1.0", "\n".join(lines) if lines else "Nenhuma alteracao local.")
            self.diff_text.configure(state="disabled")
        complete = str(self.imported_record.get("completude", "")).strip().lower() == "completa"
        self.save_button.configure(state="normal" if self.imported_record and complete and lines else "disabled")
        trusted_baseline = bool(self._trusted_record_source())
        live_snapshot = self._has_live_snapshot()
        justification = self.justification.get("1.0", END).strip() if self.justification else ""
        ready_for_portal = bool((trusted_baseline or live_snapshot) and self._number_matches_baseline())
        self.execute_real_button.configure(
            state="normal"
            if self.imported_record and complete and ready_for_portal and lines and justification
            else "disabled"
        )
        self.test_before_submit_button.configure(
            state="normal"
            if self.imported_record and complete and ready_for_portal and lines and justification
            else "disabled"
        )

    def load_snapshot(self, snapshot: Mapping[str, object]) -> None:
        self.snapshot = dict(snapshot)
        central_record = str(snapshot.get("rrt_txt_central", "") or "")
        if not self.imported_record and central_record and Path(central_record).is_file():
            try:
                self.imported_record = parse_record(central_record)
            except Exception:
                pass
        portal_fields = snapshot.get("fields", {})
        portal_activities = snapshot.get("atividades", [])
        if (
            str(snapshot.get("completude", "")).strip().lower() == "completa"
            and isinstance(portal_fields, Mapping)
            and isinstance(portal_activities, list)
        ):
            current = dict(self.imported_record)
            current.update(
                {
                    "numero_rrt": snapshot.get("numero_rrt", current.get("numero_rrt", "")),
                    "modalidade": snapshot.get("modalidade", current.get("modalidade", "")),
                    "origem_dados": "editor_siccau",
                    "completude": "completa",
                    "descricao_servico": portal_fields.get("descricao_servico", ""),
                    "atividades": portal_activities,
                }
            )
            self.imported_record = current
        self._render_local_editor()
        if str(snapshot.get("completude", "")).strip().lower() == "completa":
            self.status_var.set("Editor inspecionado sem envio. Atividades e descricao foram carregadas do SICCAU.")
        else:
            self.status_var.set("Snapshot parcial salvo. Use Inspecionar editor para carregar atividades e descricao reais.")

    def _build_proposal(self, *, automatic_submission_enabled: bool) -> Optional[Dict[str, object]]:
        if not self.imported_record:
            messagebox.showwarning(APP_TITLE, "Importe uma ficha TXT antes de preparar o rascunho.")
            return None
        if str(self.imported_record.get("completude", "")).strip().lower() != "completa":
            messagebox.showwarning(
                APP_TITLE,
                "Esta ficha e parcial. Atividades e descricao ainda precisam ser lidas dentro do editor do SICCAU antes de preparar alteracoes.",
            )
            return None
        diff_lines = self._diff_lines()
        if not diff_lines:
            messagebox.showwarning(APP_TITLE, "Altere ao menos uma atividade ou a descricao.")
            return None
        justification = self.justification.get("1.0", END).strip() if self.justification else ""
        if not justification:
            messagebox.showwarning(APP_TITLE, "Informe a justificativa obrigatoria.")
            return None
        trusted_source = self._trusted_record_source()
        has_live_snapshot = self._has_live_snapshot()
        typed_number = self.number_var.get().strip()
        if not typed_number:
            messagebox.showwarning(APP_TITLE, "Informe o numero da RRT.")
            return None
        if automatic_submission_enabled and not (trusted_source or has_live_snapshot):
            messagebox.showwarning(
                APP_TITLE,
                "Use uma ficha TXT completa gerada pelo programa ou clique em Inspecionar editor antes de executar.",
            )
            return None
        if automatic_submission_enabled and not self._number_matches_baseline():
            messagebox.showwarning(
                APP_TITLE,
                "O numero informado nao corresponde a ficha ou inspecao carregada. Reimporte a ficha ou inspecione novamente.",
            )
            return None
        return {
            "numero_rrt": typed_number,
            "modalidade": self.snapshot.get("modalidade", "") or self.imported_record.get("modalidade", ""),
            "snapshot_hash": self.snapshot.get("snapshot_hash", ""),
            "baseline_record": self.imported_record,
            "baseline_source": trusted_source or "editor_siccau",
            "desired": {
                "atividades": self._desired_activities(),
                "descricao_servico": self.description.get("1.0", END).strip() if self.description else "",
            },
            "diff": diff_lines,
            "justificativa": justification,
            "client_folder": self.client_folder_var.get().strip(),
            "automatic_submission_enabled": automatic_submission_enabled,
        }

    def save_draft(self) -> None:
        proposal = self._build_proposal(automatic_submission_enabled=False)
        if not proposal:
            return
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        path = CONFIG_DIR / "retificacao_pendente.json"
        path.write_text(json.dumps(proposal, ensure_ascii=False, indent=2), encoding="utf-8")
        self.status_var.set(f"Rascunho local salvo: {path}")
        messagebox.showinfo(
            APP_TITLE,
            "Rascunho local salvo. Nenhuma alteracao foi enviada ao SICCAU.\n\n"
            "Use Executar retificacao real somente depois de revisar o comparativo e confirmar os dados atuais.",
        )

    def execute_real(self) -> None:
        proposal = self._build_proposal(automatic_submission_enabled=True)
        if not proposal:
            return
        numero = str(proposal.get("numero_rrt", "")).strip()
        diff_lines = proposal.get("diff", [])
        if not messagebox.askyesno(
            APP_TITLE,
            "ATENCAO: esta acao enviara uma retificacao real ao SICCAU.\n\n"
            f"RRT: {numero}\n\n"
            + "\n".join(str(line) for line in diff_lines)
            + "\n\nDeseja continuar?",
        ):
            return
        expected = f"RETIFICAR {numero}"
        typed = simpledialog.askstring(
            APP_TITLE,
            f"Para confirmar o envio real, digite exatamente:\n{expected}",
            parent=self.window,
        )
        if typed != expected:
            messagebox.showwarning(APP_TITLE, "Confirmacao diferente do texto esperado. Nenhuma retificacao foi enviada.")
            return
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        path = CONFIG_DIR / "retificacao_pendente.json"
        path.write_text(json.dumps(proposal, ensure_ascii=False, indent=2), encoding="utf-8")
        self.gui.run_retification_execute(path, parar_antes_confirmar=False)

    def test_before_submit(self) -> None:
        proposal = self._build_proposal(automatic_submission_enabled=True)
        if not proposal:
            return
        numero = str(proposal.get("numero_rrt", "")).strip()
        if not messagebox.askyesno(
            APP_TITLE,
            "O programa aplicara as alteracoes no editor do SICCAU apenas para validar o fluxo.\n\n"
            "Ele devera parar antes da confirmacao final e cancelar o rascunho.\n\n"
            f"RRT: {numero}\n\nDeseja continuar com o teste sem envio?",
        ):
            return
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        path = CONFIG_DIR / "retificacao_pendente.json"
        path.write_text(json.dumps(proposal, ensure_ascii=False, indent=2), encoding="utf-8")
        self.gui.run_retification_execute(path, parar_antes_confirmar=True)

    def close(self) -> None:
        if self.window.winfo_exists():
            self.window.destroy()
        self.gui.retification_window = None


class RrtGui:
    def __init__(self, root: Tk) -> None:
        self.root = root
        self.base_dir = app_base_dir()
        self.input_dir = app_input_dir()
        self.output_dir = app_output_dir()
        self.manifest_path = app_converted_dir() / "manifesto_lote.json"
        self.msg_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.process: Optional[subprocess.Popen[str]] = None
        self.reader_thread: Optional[threading.Thread] = None
        self.running = False
        self.validation_ready = False
        self.run_started_at = 0.0
        self.process_output_lines: List[str] = []
        self.save_after_id: Optional[str] = None
        self.current_kind = ""
        self.logo_image: Optional[tk.PhotoImage] = None
        self.activity_window: Optional[tk.Toplevel] = None
        self.activity_notebook: Optional[ttk.Notebook] = None
        self.form_creator_window: Optional[FormCreatorWindow] = None
        self.descritivo_window: Optional[DescritivoWindow] = None
        self.calculo_mezanino_window: Optional[CalculoMezaninoWindow] = None
        self.memorial_calculo_window: Optional[MemorialCalculoWindow] = None
        self.projeto_completo_window: Optional["ProjetoCompletoWindow"] = None
        self.retification_window: Optional[SafeRetificationWindow] = None
        self.pending_approval_number = ""
        self.batch_items: List[BatchItem] = []
        self.pending_activity_state_by_origin: Dict[str, Dict[str, Dict[str, Dict[str, object]]]] = {}

        cfg = load_config()
        saved_password = ""
        self.password_store_error = ""
        try:
            saved_password = load_siccau_password() if has_saved_siccau_password() else ""
        except PasswordStoreError as exc:
            self.password_store_error = str(exc)
        self.login_var = StringVar(value=cfg.get("login", ""))
        self.password_var = StringVar(value=saved_password)
        self.save_password_var = BooleanVar(value=bool(saved_password))
        self.password_store_status_var = StringVar(value=self._password_store_status())
        self.show_password_var = BooleanVar(value=True)
        self.show_browser_var = BooleanVar(value=False)
        self.status_var = StringVar(value="Pronto.")
        self.catalog_status_var = StringVar(value="")
        self.batch_summary_var = StringVar(value="Lote vazio.")
        self.validation_status_var = StringVar(value="Valide os formulários para ver o resumo.")
        self.files: List[Path] = []
        self.manifest_items: List[dict] = []
        self.activity_state: Dict[str, Dict[str, Dict[str, Dict[str, object]]]] = {}
        self.activity_rows: Dict[str, Dict[str, List[ActivityRow]]] = {}
        self.validation_issues: List[Dict[str, str]] = []
        self.catalog = load_activity_catalog(self.base_dir)

        self._build_ui()
        self._load_existing_input_files()
        self._update_catalog_status()
        self._update_action_states()
        self._schedule_queue_pump()
        self.root.after(100, self._show_startup_integrity_error)

    def _build_ui(self) -> None:
        self.root.title(APP_TITLE)
        self.root.geometry("1140x760")
        self.root.minsize(940, 620)
        self.root.configure(bg=DOC_BG)

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(".", font=("Segoe UI", 9))
        style.configure("TFrame", background=DOC_BG)
        style.configure("Panel.TFrame", background=DOC_PANEL)
        style.configure("TLabelframe", background=DOC_BG, bordercolor=DOC_LINE)
        style.configure("TLabelframe.Label", background=DOC_BG, foreground=DOC_BLUE_DARK, font=("Segoe UI", 10, "bold"))
        style.configure("Primary.TButton", padding=(14, 8), background=DOC_BLUE, foreground="white")
        style.configure("Accent.TButton", padding=(12, 7), background=DOC_GREEN, foreground=DOC_BLUE_DARK)
        style.configure("Header.TLabel", background=DOC_PANEL, foreground=DOC_BLUE_DARK, font=("Segoe UI", 18, "bold"))
        style.configure("SubHeader.TLabel", background=DOC_PANEL, foreground=DOC_MUTED, font=("Segoe UI", 9))
        style.configure("Small.TLabel", background=DOC_BG, foreground=DOC_MUTED, font=("Segoe UI", 9))
        style.configure("Status.TLabel", background=DOC_BG, foreground=DOC_BLUE_DARK, font=("Segoe UI", 9, "bold"))

        main = ttk.Frame(self.root, padding=14)
        main.pack(fill=BOTH, expand=True)
        main.columnconfigure(0, weight=1)
        main.columnconfigure(1, weight=1)
        main.rowconfigure(4, weight=1)

        header = tk.Frame(main, bg=DOC_PANEL, highlightbackground=DOC_LINE, highlightthickness=1)
        header.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        header.columnconfigure(1, weight=1)
        self._load_logo(header)
        title_box = tk.Frame(header, bg=DOC_PANEL)
        title_box.grid(row=0, column=1, sticky="w", padx=(14, 0), pady=10)
        ttk.Label(title_box, text="DOC RRT Assistente", style="Header.TLabel").pack(anchor="w")
        ttk.Label(title_box, text="Formulários, atividades e emissão em lote", style="SubHeader.TLabel").pack(anchor="w")
        ttk.Button(header, text="Abrir saída", command=self.open_output_dir).grid(row=0, column=2, padx=12, pady=12)

        credentials = ttk.LabelFrame(main, text="Acesso ao SICCAU", padding=10)
        credentials.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        credentials.columnconfigure(1, weight=1)
        credentials.columnconfigure(3, weight=1)
        ttk.Label(credentials, text="Login/CPF").grid(row=0, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(credentials, textvariable=self.login_var).grid(row=0, column=1, sticky="ew", padx=(0, 16))
        ttk.Label(credentials, text="Senha").grid(row=0, column=2, sticky="w", padx=(0, 8))
        self.password_entry = ttk.Entry(credentials, textvariable=self.password_var, show="")
        self.password_entry.grid(row=0, column=3, sticky="ew")
        password_actions = ttk.Frame(credentials)
        password_actions.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(8, 0))
        ttk.Checkbutton(
            password_actions,
            text="Mostrar senha",
            variable=self.show_password_var,
            command=self._update_password_visibility,
        ).pack(side=LEFT)
        ttk.Checkbutton(
            password_actions,
            text="Salvar senha neste computador",
            variable=self.save_password_var,
        ).pack(side=LEFT, padx=(12, 0))
        ttk.Button(password_actions, text="Apagar senha salva", command=self.clear_saved_password).pack(side=LEFT, padx=(8, 0))
        ttk.Label(password_actions, textvariable=self.password_store_status_var, style="Small.TLabel").pack(side=LEFT, padx=(10, 0))
        ttk.Checkbutton(
            credentials,
            text="Mostrar navegador do SICCAU",
            variable=self.show_browser_var,
        ).grid(row=2, column=0, columnspan=4, sticky="w", pady=(4, 0))
        self.login_var.trace_add("write", lambda *_: self._schedule_save_login())

        files_frame = ttk.LabelFrame(main, text="1. Formulários Word", padding=10)
        files_frame.grid(row=2, column=0, sticky="nsew", padx=(0, 8), pady=(0, 8))
        files_frame.columnconfigure(0, weight=1)
        select_row = ttk.Frame(files_frame)
        select_row.grid(row=0, column=0, sticky="ew")
        ttk.Button(select_row, text="Adicionar formulários Word", command=self.select_files, style="Primary.TButton").pack(side=LEFT)
        self.create_form_button = ttk.Button(select_row, text="Criar formulário", command=self.open_form_creator)
        self.create_form_button.pack(side=LEFT, padx=(8, 0))
        manage_row = ttk.Frame(files_frame)
        manage_row.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        ttk.Button(manage_row, text="Remover selecionados", command=self.remove_selected_files).pack(side=LEFT)
        ttk.Button(manage_row, text="Limpar lote", command=self.clear_file_list).pack(side=LEFT, padx=(8, 0))
        ttk.Button(manage_row, text="Histórico", command=self.open_history_window).pack(side=LEFT, padx=(8, 0))
        self.file_list = ttk.Treeview(files_frame, columns=("folder", "type", "activities", "files", "status"), show="tree headings", height=6)
        self.file_list.heading("#0", text="Formulário")
        self.file_list.heading("folder", text="Pasta original")
        self.file_list.heading("type", text="Tipo")
        self.file_list.heading("activities", text="Atividades")
        self.file_list.heading("files", text="Arquivos")
        self.file_list.heading("status", text="Status")
        self.file_list.column("#0", width=145, stretch=True)
        self.file_list.column("folder", width=230, stretch=True)
        self.file_list.column("type", width=60, stretch=False)
        self.file_list.column("activities", width=85, stretch=False)
        self.file_list.column("files", width=85, stretch=False)
        self.file_list.column("status", width=90, stretch=False)
        self.file_list.grid(row=2, column=0, sticky="ew", pady=(8, 0))

        action_frame = ttk.LabelFrame(main, text="2. Validar, vincular atividades e executar", padding=10)
        action_frame.grid(row=2, column=1, sticky="nsew", padx=(8, 0), pady=(0, 8))
        action_frame.columnconfigure(0, weight=1)
        button_row = ttk.Frame(action_frame)
        button_row.grid(row=0, column=0, sticky="ew")
        self.validate_button = ttk.Button(button_row, text="Validar", command=lambda: self.run_worker(validate=True), style="Primary.TButton")
        self.validate_button.pack(side=LEFT)
        self.edit_activities_button = ttk.Button(button_row, text="Vincular Atividades", command=self.open_activity_editor, state="disabled")
        self.edit_activities_button.pack(side=LEFT, padx=(8, 0))
        self.execute_button = ttk.Button(button_row, text="Executar", command=lambda: self.run_worker(validate=False), style="Accent.TButton", state="disabled")
        self.execute_button.pack(side=LEFT, padx=(8, 0))
        progress_row = ttk.Frame(action_frame)
        progress_row.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.progress = ttk.Progressbar(progress_row, mode="indeterminate", length=180)
        self.progress.pack(side=LEFT)
        ttk.Label(progress_row, textvariable=self.status_var, style="Status.TLabel").pack(side=LEFT, padx=(10, 0))
        summary_box = ttk.LabelFrame(action_frame, text="Resumo rapido", padding=8)
        summary_box.grid(row=2, column=0, sticky="ew", pady=(10, 0))
        ttk.Label(summary_box, textvariable=self.batch_summary_var, style="Small.TLabel", wraplength=430).pack(anchor="w")

        portal_tools = ttk.LabelFrame(main, text="Ferramentas", padding=10)
        portal_tools.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        tool_row = ttk.Frame(portal_tools)
        tool_row.grid(row=0, column=0, sticky="ew")
        self.refresh_catalog_button = ttk.Button(tool_row, text="Atualizar atividades do CAU", command=self.refresh_activity_catalog)
        self.refresh_catalog_button.pack(side=LEFT)
        self.retification_button = ttk.Button(tool_row, text="Retificar RRT", command=self.open_retification_window)
        self.retification_button.pack(side=LEFT, padx=(8, 0))
        self.approval_button = ttk.Button(tool_row, text="Consultar RRT Definitiva", command=self.consult_approval)
        self.approval_button.pack(side=LEFT, padx=(8, 0))
        self.descritivo_button = ttk.Button(tool_row, text="Descritivo RRT", command=self.open_descritivo_window)
        self.descritivo_button.pack(side=LEFT, padx=(8, 0))
        self.calculo_mezanino_button = ttk.Button(tool_row, text="Cálculo Mezanino", command=self.open_calculo_mezanino_window)
        self.calculo_mezanino_button.pack(side=LEFT, padx=(8, 0))
        self.memorial_calculo_button = ttk.Button(tool_row, text="Memorial de Cálculo", command=self.open_memorial_calculo_window)
        self.memorial_calculo_button.pack(side=LEFT, padx=(8, 0))
        self.projeto_completo_button = ttk.Button(tool_row, text="Projeto Completo", command=self.open_projeto_completo_window)
        self.projeto_completo_button.pack(side=LEFT, padx=(8, 0))
        self.package_check_button = ttk.Button(tool_row, text="Verificar instalação", command=self.open_package_check_window)
        self.package_check_button.pack(side=LEFT, padx=(8, 0))
        ttk.Label(portal_tools, textvariable=self.catalog_status_var, style="Small.TLabel").grid(row=1, column=0, sticky="w", pady=(8, 0))
        ttk.Label(portal_tools, text="Atualize somente quando quiser renovar a lista de atividades do CAU.", style="Small.TLabel").grid(row=2, column=0, sticky="w", pady=(3, 0))

        result_frame = ttk.LabelFrame(main, text="Resultado da validação", padding=10)
        result_frame.grid(row=4, column=0, sticky="nsew", padx=(0, 8))
        result_frame.rowconfigure(1, weight=1)
        result_frame.columnconfigure(0, weight=1)
        ttk.Label(result_frame, textvariable=self.validation_status_var, style="Status.TLabel").grid(row=0, column=0, sticky="w", pady=(0, 6))
        self.validation_text = ScrolledText(result_frame, wrap="word", height=15, font=("Segoe UI", 9), state="disabled")
        self.validation_text.grid(row=1, column=0, sticky="nsew")
        self.validation_text.tag_config("erro", foreground=DOC_ERROR)
        self.validation_text.tag_config("aviso", foreground=DOC_WARN)
        self.validation_text.tag_config("ok", foreground=DOC_OK)
        self.validation_text.tag_config("info", foreground=DOC_MUTED)

        log_frame = ttk.LabelFrame(main, text="Log", padding=10)
        log_frame.grid(row=4, column=1, sticky="nsew", padx=(8, 0))
        log_frame.rowconfigure(0, weight=1)
        log_frame.columnconfigure(0, weight=1)
        self.log_text = ScrolledText(log_frame, wrap="word", height=15, font=("Consolas", 9))
        self.log_text.grid(row=0, column=0, sticky="nsew")

        footer = ttk.Frame(main)
        footer.grid(row=5, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        ttk.Label(footer, text=f"Pasta do programa: {self.base_dir}", style="Small.TLabel").pack(side=LEFT)

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._set_validation_lines([("info", "Selecione formulários Word e clique em Validar.")])

    def _load_logo(self, parent: tk.Frame) -> None:
        for path in [app_resource_path("assets/logo_doc.png"), self.base_dir / "logo_doc.png"]:
            if not path.exists():
                continue
            try:
                image = tk.PhotoImage(file=str(path))
                height = max(image.height(), 1)
                scale = max(1, height // 70)
                if scale > 1:
                    image = image.subsample(scale, scale)
                self.logo_image = image
                tk.Label(parent, image=image, bg=DOC_PANEL).grid(row=0, column=0, padx=(12, 0), pady=10)
                try:
                    self.root.iconphoto(False, image)
                except Exception:
                    pass
                return
            except Exception:
                continue

    def _update_password_visibility(self) -> None:
        self.password_entry.configure(show="" if self.show_password_var.get() else "*")

    def _password_store_status(self) -> str:
        if self.password_store_error:
            return "Senha salva nao pode ser lida."
        if has_saved_siccau_password():
            return "Senha salva neste usuario do Windows."
        return "Senha nao salva."

    def _refresh_password_store_status(self) -> None:
        self.password_store_status_var.set(self._password_store_status())

    def clear_saved_password(self) -> None:
        if not has_saved_siccau_password():
            self._refresh_password_store_status()
            return
        if not messagebox.askyesno(APP_TITLE, "Apagar a senha do SICCAU salva neste computador?"):
            return
        try:
            clear_siccau_password()
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Nao consegui apagar a senha salva: {exc}")
            return
        self.save_password_var.set(False)
        self.password_store_error = ""
        self._refresh_password_store_status()
        messagebox.showinfo(APP_TITLE, "Senha salva apagada deste computador.")

    def _save_password_if_requested(self) -> None:
        if not self.save_password_var.get():
            return
        password = self.password_var.get()
        if not password:
            return
        try:
            save_siccau_password(password)
            self.password_store_error = ""
            self._refresh_password_store_status()
        except PasswordStoreError as exc:
            self.append_log(f"Aviso: nao consegui salvar a senha do SICCAU: {exc}\n")

    def _load_existing_input_files(self) -> None:
        self.input_dir.mkdir(parents=True, exist_ok=True)
        self.batch_items = load_batch(self.input_dir)
        self.files = [self.input_dir / item.internal_filename for item in self.batch_items]
        self.refresh_file_list()
        if self.files:
            self.append_log(f"{len(self.files)} formulario(s) ja estao na pasta de entrada.\n")

    def _update_catalog_status(self) -> None:
        project = len(self.catalog.get("project", []))
        execution = len(self.catalog.get("execution", []))
        source = str(self.catalog.get("source", "") or "catalogo")
        updated_at = str(self.catalog.get("updated_at", "") or "data não informada")
        verified_at = str(self.catalog.get("verified_at", "")).strip()
        status = f"Atividades: {project} projeto / {execution} execução | Lista: {updated_at} | Origem: {source}"
        if verified_at:
            status += f" | Login verificado: {verified_at}"
        self.catalog_status_var.set(status)

    def _runtime_ok(self, *, require_browser: bool = False) -> bool:
        issues = runtime_integrity_issues(require_worker=True, require_browser=require_browser)
        if not issues:
            return True
        messagebox.showerror(APP_TITLE, "\n".join(issues))
        return False

    def _show_startup_integrity_error(self) -> None:
        self._runtime_ok()

    def refresh_file_list(self) -> None:
        self.file_list.delete(*self.file_list.get_children())
        manifest_by_id = {str(item.get("formulario_id", "")): item for item in self.manifest_items}
        history_by_form = self._history_artifacts_by_form()
        for item in self.batch_items:
            manifest = manifest_by_id.get(item.id, {})
            original = Path(item.original_path)
            self.file_list.insert(
                "",
                END,
                iid=item.id,
                text=original.name,
                values=(
                    str(original.parent),
                    str(manifest.get("tipo", "")),
                    self._activity_summary_for_manifest(manifest),
                    self._files_summary_for_item(item.id, history_by_form),
                    "validado" if manifest else "pendente",
                ),
            )
        self._update_batch_summary()

    def _history_artifacts_by_form(self) -> Dict[str, Dict[str, bool]]:
        result: Dict[str, Dict[str, bool]] = {}
        try:
            rows = list_operations()
        except Exception:
            return result
        for row in rows:
            form_id = str(row.get("formulario_id", "") or "")
            if not form_id:
                continue
            flags = result.setdefault(form_id, {"txt": False, "pdf": False, "json": False})
            try:
                data = json.loads(str(row.get("artifacts_json", "") or "{}"))
                if isinstance(data, Mapping):
                    flags["txt"] = flags["txt"] or bool(data.get("rrt_txt_central") or data.get("rrt_txt_cliente"))
                    flags["pdf"] = flags["pdf"] or bool(data.get("pdf_central") or data.get("pdf_pasta_cliente"))
            except Exception:
                pass
            flags["json"] = flags["json"] or bool(row.get("resultado_json"))
        return result

    def _files_summary_for_item(self, form_id: str, history_by_form: Mapping[str, Mapping[str, bool]]) -> str:
        flags = history_by_form.get(form_id, {})
        parts = ["Word"]
        if flags.get("pdf"):
            parts.append("PDF")
        if flags.get("txt"):
            parts.append("TXT")
        return "+".join(parts)

    def _activity_summary_for_manifest(self, manifest: Mapping[str, object]) -> str:
        if not manifest:
            return "-"
        nome = str(manifest.get("nome_base", ""))
        if str(manifest.get("tipo", "")).lower() == "minimo":
            return "minimo"
        state = self.activity_state.get(nome, {})
        projeto = sum(1 for value in state.get("projeto", {}).values() if bool(value.get("selected", False)))
        execucao = sum(1 for value in state.get("execucao", {}).values() if bool(value.get("selected", False)))
        return f"P:{projeto} E:{execucao}"

    @staticmethod
    def _manifest_original_file_name(manifest: Mapping[str, object]) -> str:
        for key in ("original_path", "origem", "internal_filename"):
            raw = str(manifest.get(key, "") or "").strip()
            if not raw:
                continue
            name = Path(raw).name or raw
            if name:
                return name
        stem = str(manifest.get("original_stem") or manifest.get("nome_base") or "formulario").strip()
        return f"{stem or 'formulario'}.docx"

    @staticmethod
    def _manifest_original_parent_name(manifest: Mapping[str, object]) -> str:
        raw = str(manifest.get("original_path", "") or manifest.get("origem", "") or "").strip()
        if not raw:
            return ""
        parent = Path(raw).parent
        return "" if str(parent) in {"", "."} else parent.name

    def _activity_display_name_counts(self) -> Dict[str, int]:
        counts: Dict[str, int] = {}
        for item in self.manifest_items:
            name = self._manifest_original_file_name(item).lower()
            counts[name] = counts.get(name, 0) + 1
        return counts

    def _activity_display_name(self, manifest: Mapping[str, object], counts: Optional[Mapping[str, int]] = None) -> str:
        name = self._manifest_original_file_name(manifest)
        duplicate_counts = counts if counts is not None else self._activity_display_name_counts()
        if duplicate_counts.get(name.lower(), 0) <= 1:
            return name
        parent = self._manifest_original_parent_name(manifest)
        if parent:
            return f"{name} - {parent}"
        form_id = str(manifest.get("formulario_id", "") or "")[:8]
        return f"{name} - {form_id}" if form_id else name

    def _execution_checklist_text(self) -> str:
        lines: List[str] = []
        lines.append("CHECKLIST ANTES DE EXECUTAR RRT REAL")
        lines.append("")
        lines.append(f"Total de Word no lote: {len(self.batch_items)}")
        lines.append(f"RRTs planejadas: {self.planned_rrt_count()}")
        lines.append(f"Navegador visivel: {'sim' if self.show_browser_var.get() else 'nao'}")
        lines.append("")
        manifest_by_id = {str(item.get("formulario_id", "")): item for item in self.manifest_items}
        for batch in self.batch_items:
            manifest = manifest_by_id.get(batch.id, {})
            original = Path(batch.original_path)
            tipo = str(manifest.get("tipo", "") or "nao validado")
            nome = str(manifest.get("nome_base", "") or batch.internal_filename)
            lines.append(f"FORMULARIO: {original.name}")
            lines.append(f"  Pasta: {original.parent}")
            lines.append(f"  Tipo: {tipo}")
            if not manifest:
                lines.append("  Status: nao validado")
                lines.append("")
                continue
            if tipo.lower() == "minimo":
                lines.append("  Fluxo: minimo")
            else:
                state = self.activity_state.get(nome, {})
                for prefix, title in (("projeto", "Projeto"), ("execucao", "Execucao")):
                    selected = [
                        value for value in state.get(prefix, {}).values()
                        if bool(value.get("selected", False))
                    ]
                    if not selected:
                        continue
                    lines.append(f"  {title}:")
                    for value in selected:
                        code = str(value.get("code", ""))
                        occurrence = int(value.get("occurrence", 1) or 1)
                        occ = f" #{occurrence}" if occurrence > 1 else ""
                        qty = str(value.get("quantity", "")).strip()
                        unit = str(value.get("unit", "")).strip()
                        label = str(value.get("label", "")).strip()
                        lines.append(f"    - {code}{occ}: {qty} {unit} | {label}")
            lines.append("")
        if self.validation_issues:
            lines.append("AVISOS/ERROS DA VALIDACAO:")
            for issue in self.validation_issues:
                lines.append(f"  {issue.get('level', '').upper()} | {issue.get('form', '')}: {issue.get('message', '')}")
        else:
            lines.append("Validacao: nenhum erro encontrado.")
        return "\n".join(lines).strip() + "\n"

    def _confirm_execution_checklist(self) -> bool:
        result = {"confirmed": False}
        window = tk.Toplevel(self.root)
        window.title("Checklist antes de executar")
        window.geometry("820x620")
        window.minsize(680, 480)
        window.configure(bg=DOC_BG)
        window.transient(self.root)
        window.grab_set()

        ttk.Label(
            window,
            text="Revise antes de criar RRT real no SICCAU",
            style="Status.TLabel",
            padding=(12, 12, 12, 4),
        ).pack(fill=X)
        text = ScrolledText(window, wrap="word", font=("Consolas", 9), height=24)
        text.pack(fill=BOTH, expand=True, padx=12, pady=(0, 10))
        text.insert("1.0", self._execution_checklist_text())
        text.configure(state="disabled")

        footer = ttk.Frame(window, padding=(12, 0, 12, 12))
        footer.pack(fill=X)
        ttk.Label(
            footer,
            text="A execução real criará RRT(s) e tentará baixar boleto(s).",
            style="Small.TLabel",
        ).pack(side=LEFT)

        def confirm() -> None:
            result["confirmed"] = True
            window.destroy()

        def cancel() -> None:
            result["confirmed"] = False
            window.destroy()

        ttk.Button(footer, text="Cancelar", command=cancel).pack(side=RIGHT)
        ttk.Button(footer, text="Confirmar execução real", command=confirm, style="Accent.TButton").pack(side=RIGHT, padx=(0, 8))
        window.protocol("WM_DELETE_WINDOW", cancel)
        self.root.wait_window(window)
        return bool(result["confirmed"])

    def _update_batch_summary(self) -> None:
        total = len(self.batch_items)
        if not total:
            self.batch_summary_var.set("Lote vazio.")
            return
        valid = len(self.manifest_items)
        errors = sum(1 for issue in self.validation_issues if issue.get("level") == "erro")
        warnings = sum(1 for issue in self.validation_issues if issue.get("level") == "aviso")
        planned = self.planned_rrt_count() if self.manifest_items else 0
        self.batch_summary_var.set(
            f"{total} Word no lote | {valid} validado(s) | {planned} RRT planejada(s) | "
            f"{errors} erro(s), {warnings} aviso(s)"
        )

    def append_log(self, text: str) -> None:
        self.log_text.insert(END, text)
        self.log_text.see(END)

    def _create_state_backup(self, reason: str) -> Optional[Path]:
        try:
            path = create_state_backup(reason, input_dir=self.input_dir, converted_dir=app_converted_dir())
            self.append_log(f"Backup local criado: {path}\n")
            return path
        except Exception as exc:
            self.append_log(f"Aviso: nao consegui criar backup local ({reason}): {exc}\n")
            return None

    def _set_validation_lines(self, lines: List[Tuple[str, str]]) -> None:
        self.validation_text.configure(state="normal")
        self.validation_text.delete("1.0", END)
        for tag, line in lines:
            self.validation_text.insert(END, line + "\n", tag)
        self.validation_text.configure(state="disabled")

    def select_files(self) -> None:
        selected = filedialog.askopenfilenames(
            title="Selecionar formularios Word",
            filetypes=[("Formularios Word", "*.docx"), ("Todos os arquivos", "*.*")],
        )
        if not selected:
            self.status_var.set("Selecao cancelada. Nada foi alterado.")
            return

        try:
            self._create_state_backup("antes_adicionar_formularios")
            added = add_sources(self.input_dir, selected)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            self.status_var.set("Falha ao preparar formularios.")
            return

        self.pending_activity_state_by_origin = self._capture_activity_state_by_origin()
        self.batch_items = load_batch(self.input_dir)
        self.files = [self.input_dir / item.internal_filename for item in self.batch_items]
        self._reset_loaded_forms(preserve_pending=True)
        self.refresh_file_list()
        self.append_log("\nFormularios adicionados ao lote:\n")
        for item in added:
            self.append_log(f"  - {item.original_path}\n")
        self.status_var.set(f"{len(self.batch_items)} formulario(s) no lote.")

    def open_form_creator(self) -> None:
        if self.running:
            return
        if self.form_creator_window and self.form_creator_window.window.winfo_exists():
            self.form_creator_window.window.lift()
            return
        self.form_creator_window = FormCreatorWindow(self.root, self._create_formulario)

    def open_descritivo_window(self) -> None:
        if self.descritivo_window and self.descritivo_window.window.winfo_exists():
            self.descritivo_window.window.lift()
            return
        self.descritivo_window = DescritivoWindow(self.root)

    def open_calculo_mezanino_window(self) -> None:
        if self.calculo_mezanino_window and self.calculo_mezanino_window.window.winfo_exists():
            self.calculo_mezanino_window.window.lift()
            return
        self.calculo_mezanino_window = CalculoMezaninoWindow(self.root)

    def open_memorial_calculo_window(self) -> None:
        if self.memorial_calculo_window and self.memorial_calculo_window.window.winfo_exists():
            self.memorial_calculo_window.window.lift()
            return
        self.memorial_calculo_window = MemorialCalculoWindow(self.root)

    def open_projeto_completo_window(self) -> None:
        if self.running:
            return
        if self.projeto_completo_window and self.projeto_completo_window.window.winfo_exists():
            self.projeto_completo_window.window.lift()
            return
        self.projeto_completo_window = ProjetoCompletoWindow(self)

    def _create_formulario(self, values: Mapping[str, str]) -> None:
        tipo = str(values.get("tipo_rrt", "simples")).strip().lower()
        if tipo == "minimo" and not str(values.get("area_total_m2", "")).strip():
            messagebox.showwarning(APP_TITLE, "Informe a área total para criar uma RRT mínima.")
            return
        try:
            destination = filedialog.askdirectory(title="Escolha a pasta do cliente para salvar o formulario")
            if not destination:
                self.status_var.set("Criacao cancelada. Nada foi alterado.")
                return
            self._create_state_backup("antes_criar_formulario")
            created, archived = create_formulario(
                tipo,
                values,
                input_dir=Path(destination),
                history_dir=app_created_forms_history_dir(),
            )
            add_sources(self.input_dir, [created], source_kind="created")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return

        self.pending_activity_state_by_origin = self._capture_activity_state_by_origin()
        self.batch_items = load_batch(self.input_dir)
        self.files = [self.input_dir / item.internal_filename for item in self.batch_items]
        self._reset_loaded_forms(preserve_pending=True)
        self.refresh_file_list()
        self.append_log(f"\nFormulário criado: {created}\n")
        self.append_log(f"Cópia de histórico: {archived}\n")
        self.status_var.set(f"Formulário criado: {created.name}")
        if self.form_creator_window:
            self.form_creator_window.close()
            self.form_creator_window = None
        self.run_worker(validate=True)

    def clear_file_list(self) -> None:
        if self.batch_items and not messagebox.askyesno(APP_TITLE, "Limpar o lote atual? Os Word originais dos clientes serao preservados."):
            return
        self._create_state_backup("antes_limpar_lote")
        clear_batch(self.input_dir)
        self.batch_items = []
        self.files = []
        self._reset_loaded_forms()
        self.refresh_file_list()
        self.status_var.set("Lote limpo. Os Word originais foram preservados.")

    def remove_selected_files(self) -> None:
        selected = list(self.file_list.selection())
        if not selected:
            messagebox.showwarning(APP_TITLE, "Selecione ao menos um formulario para remover do lote.")
            return
        self._create_state_backup("antes_remover_formularios")
        self.pending_activity_state_by_origin = self._capture_activity_state_by_origin()
        self.batch_items = remove_items(self.input_dir, selected)
        self.files = [self.input_dir / item.internal_filename for item in self.batch_items]
        self._reset_loaded_forms(preserve_pending=True)
        self.refresh_file_list()
        self.status_var.set(f"{len(self.batch_items)} formulario(s) no lote.")

    def _reset_loaded_forms(self, *, preserve_pending: bool = False) -> None:
        self.manifest_items = []
        self.activity_state = {}
        self.activity_rows = {}
        self.validation_issues = []
        self.validation_ready = False
        if not preserve_pending:
            self.pending_activity_state_by_origin = {}
        self._close_activity_editor()
        self.validation_status_var.set("Valide os formulários para ver o resumo.")
        self._set_validation_lines([("info", "Clique em Validar para converter os Word e escolher atividades no EXE.")])
        self._update_action_states()

    def _schedule_save_login(self) -> None:
        if self.save_after_id:
            self.root.after_cancel(self.save_after_id)
        self.save_after_id = self.root.after(700, self._save_login)

    def _save_login(self) -> None:
        self.save_after_id = None
        try:
            save_config(self.login_var.get())
        except Exception as exc:
            self.append_log(f"Aviso: nao consegui salvar o login: {exc}\n")

    def _set_running(self, running: bool, status: str) -> None:
        self.running = running
        self.status_var.set(status)
        self._update_action_states()
        if running:
            self.progress.start(12)
        else:
            self.progress.stop()

    def _update_action_states(self) -> None:
        default_state = "disabled" if self.running else "normal"
        self.validate_button.configure(state=default_state)
        self.refresh_catalog_button.configure(state=default_state)
        self.create_form_button.configure(state=default_state)
        self.retification_button.configure(state=default_state)
        self.approval_button.configure(state=default_state)
        self.descritivo_button.configure(state=default_state)
        self.calculo_mezanino_button.configure(state=default_state)
        self.memorial_calculo_button.configure(state=default_state)
        self.projeto_completo_button.configure(state=default_state)
        self.package_check_button.configure(state=default_state)
        self.edit_activities_button.configure(
            state="normal" if self.manifest_items and not self.running else "disabled"
        )
        self.execute_button.configure(
            state="normal" if self.validation_ready and not self.running else "disabled"
        )

    def _worker_env(self, include_credentials: bool) -> dict:
        env = os.environ.copy()
        env.pop("RRT_CAU_LOGIN", None)
        env.pop("RRT_CAU_SENHA", None)
        env["PYTHONIOENCODING"] = "utf-8"
        env["PYTHONUTF8"] = "1"
        browser_path = app_browser_dir()
        if browser_path.exists():
            env["PLAYWRIGHT_BROWSERS_PATH"] = str(browser_path)
        if include_credentials:
            env["RRT_CAU_LOGIN"] = self.login_var.get().strip()
            env["RRT_CAU_SENHA"] = self.password_var.get()
            self._save_password_if_requested()
        return env

    def _start_process(self, kind: str, cmd: List[str], env: dict, heading: str) -> None:
        self.current_kind = kind
        self.run_started_at = time.time()
        self.process_output_lines = []
        self.append_log("\n" + "=" * 72 + "\n")
        self.append_log(heading + "\n")
        self.append_log(f"Comando: {' '.join(cmd)}\n\n")
        self._set_running(True, "Rodando...")

        def worker() -> None:
            try:
                self.process = subprocess.Popen(
                    cmd,
                    cwd=str(self.base_dir),
                    env=env,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.STDOUT,
                    text=True,
                    encoding="utf-8",
                    errors="replace",
                    bufsize=1,
                    creationflags=CREATE_NO_WINDOW,
                )
                assert self.process.stdout is not None
                for line in self.process.stdout:
                    self.msg_queue.put(("line", line))
                code = self.process.wait()
                self.msg_queue.put(("done", (code, kind)))
            except Exception as exc:
                self.msg_queue.put(("error", exc))

        self.reader_thread = threading.Thread(target=worker, daemon=True)
        self.reader_thread.start()

    def run_worker(self, validate: bool) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=not validate):
            return
        if not self.files and not any(self.input_dir.glob("*.docx")):
            messagebox.showwarning(APP_TITLE, "Selecione ao menos um formulario .docx.")
            return

        if not validate:
            if not self.manifest_items:
                messagebox.showwarning(APP_TITLE, "Clique em Validar antes de executar.")
                return
            if not self.validate_current_forms(show_dialog=True):
                return

        login = self.login_var.get().strip()
        senha = self.password_var.get()
        if not validate and (not login or not senha):
            messagebox.showwarning(APP_TITLE, "Informe login e senha antes de executar.")
            return
        if not validate:
            planned = self.planned_rrt_count()
            if planned <= 0:
                messagebox.showwarning(APP_TITLE, "Nenhuma RRT planejada para executar.")
                return
            if not self._confirm_execution_checklist():
                self.status_var.set("Execução cancelada. Nenhuma RRT foi enviada.")
                return

        try:
            save_config(login)
        except Exception as exc:
            self.append_log(f"Aviso: nao consegui salvar o login: {exc}\n")

        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return

        cmd.extend(["--timeout", "20"])
        if validate:
            self.validation_ready = False
            self._update_action_states()
            cmd.append("--somente-preparar")
        elif self.show_browser_var.get():
            cmd.append("--visivel")

        try:
            self._create_state_backup("antes_validar" if validate else "antes_executar_rrt_real")
            overrides = self.write_activity_overrides()
            if overrides:
                cmd.extend(["--activity-overrides", str(overrides)])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return

        env = self._worker_env(include_credentials=not validate)
        if validate:
            heading = "Validando formularios..."
        elif self.show_browser_var.get():
            heading = "Executando lote com navegador visivel..."
        else:
            heading = "Executando lote no modo oculto..."
        self._start_process("validate" if validate else "execute", cmd, env, heading)

    def rerun_failed_history_row(self, row: Mapping[str, object]) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha antes de reexecutar a falha.")
            return
        form_id = str(row.get("formulario_id", "") or "").strip()
        origem = str(row.get("origem", "") or "").strip()
        fluxo = str(row.get("fluxo", "") or "").strip().lower()
        if fluxo not in {"minimo", "projeto", "execucao"}:
            messagebox.showwarning(APP_TITLE, "A falha selecionada nao possui fluxo reexecutavel.")
            return

        current_ids = {str(item.get("formulario_id", "") or "") for item in self.manifest_items}
        current_origins = {str(Path(item.original_path).resolve()).lower() for item in self.batch_items}
        origem_path = Path(origem) if origem else None
        if form_id not in current_ids and (not origem_path or str(origem_path.resolve()).lower() not in current_origins):
            if origem_path and origem_path.is_file() and origem_path.suffix.lower() == ".docx":
                try:
                    self._create_state_backup("antes_recolocar_falha_no_lote")
                    add_sources(self.input_dir, [origem_path])
                    self.batch_items = load_batch(self.input_dir)
                    self.files = [self.input_dir / item.internal_filename for item in self.batch_items]
                    self._reset_loaded_forms()
                    self.refresh_file_list()
                    self.status_var.set("Word recolocado no lote. Valide e confira atividades antes de reexecutar.")
                    messagebox.showinfo(
                        APP_TITLE,
                        "O Word da falha foi recolocado no lote. Clique em Validar, confira as atividades e depois use Reexecutar falha novamente.",
                    )
                    return
                except Exception as exc:
                    messagebox.showerror(APP_TITLE, f"Nao consegui recolocar o Word no lote:\n{exc}")
                    return
            messagebox.showwarning(
                APP_TITLE,
                "O formulario da falha nao esta no lote atual. Adicione o Word original, valide e tente novamente.",
            )
            return

        if not self.manifest_items:
            messagebox.showwarning(APP_TITLE, "Valide o lote antes de reexecutar uma falha.")
            return
        if not self.validate_current_forms(show_dialog=True):
            return
        if not messagebox.askyesno(
            APP_TITLE,
            f"Reexecutar somente a falha anterior ao envio?\n\nFluxo: {fluxo}\nOrigem: {origem or form_id}",
        ):
            return

        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(["--timeout", "20", "--fluxo", fluxo])
        if form_id:
            cmd.extend(["--formulario-ids", form_id])
        if origem:
            cmd.extend(["--origens", origem])
        if self.show_browser_var.get():
            cmd.append("--visivel")
        try:
            self._create_state_backup("antes_reexecutar_falha")
            overrides = self.write_activity_overrides()
            if overrides:
                cmd.extend(["--activity-overrides", str(overrides)])
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        self._start_process(
            "execute",
            cmd,
            self._worker_env(include_credentials=True),
            f"Reexecutando somente falha anterior ao envio | fluxo={fluxo}...",
        )

    def refresh_activity_catalog(self) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha para atualizar as atividades do CAU.")
            return
        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(["--timeout", "20", "--atualizar-catalogo-atividades"])
        if self.show_browser_var.get():
            cmd.append("--visivel")
        self._start_process("catalog", cmd, self._worker_env(include_credentials=True), "Verificando login e catalogo local com seguranca...")

    def open_retification_window(self, numero_rrt: str = "", record_path: str = "") -> None:
        if self.running:
            return
        if self.retification_window and self.retification_window.window.winfo_exists():
            self.retification_window.window.lift()
            self.retification_window.prefill(numero_rrt, record_path)
            return
        self.retification_window = SafeRetificationWindow(self)
        self.retification_window.prefill(numero_rrt, record_path)

    def run_retification_consult(self, numero_rrt: str) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha para consultar a RRT.")
            return
        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(["--timeout", "20", "--consultar-retificacao", numero_rrt])
        if self.retification_window:
            client_folder = self.retification_window.client_folder_var.get().strip()
            if client_folder:
                cmd.extend(["--pasta-cliente-retificacao", client_folder])
        if self.show_browser_var.get():
            cmd.append("--visivel")
        self._start_process("retification_consult", cmd, self._worker_env(include_credentials=True), f"Consultando RRT {numero_rrt} sem alterar dados...")

    def run_retification_inspection(self, numero_rrt: str) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha para inspecionar a RRT.")
            return
        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(["--timeout", "20", "--inspecionar-retificacao", numero_rrt, "--parar-em", "atividades"])
        if self.retification_window:
            client_folder = self.retification_window.client_folder_var.get().strip()
            if client_folder:
                cmd.extend(["--pasta-cliente-retificacao", client_folder])
        if self.show_browser_var.get():
            cmd.append("--visivel")
        self._start_process(
            "retification_inspection",
            cmd,
            self._worker_env(include_credentials=True),
            f"Inspecionando editor da RRT {numero_rrt} sem envio...",
        )

    def run_retification_execute(self, proposal_path: Path, *, parar_antes_confirmar: bool) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha para executar a retificacao.")
            return
        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(["--timeout", "20", "--executar-retificacao", str(proposal_path)])
        if parar_antes_confirmar:
            cmd.append("--parar-antes-confirmar")
        if self.show_browser_var.get():
            cmd.append("--visivel")
        heading = "Preparando retificacao em modo teste seguro..." if parar_antes_confirmar else "Executando retificacao real..."
        self._start_process("retification_execute", cmd, self._worker_env(include_credentials=True), heading)

    def consult_approval(self, numero_rrt: str = "") -> None:
        if self.running:
            return
        numero = str(numero_rrt or "").strip()
        if not numero:
            numero = str(
                simpledialog.askstring(
                    APP_TITLE,
                    "Informe o numero da RRT para consultar a RRT definitiva:",
                    parent=self.root,
                )
                or ""
            ).strip()
        if not numero:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha para consultar a RRT definitiva.")
            return
        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(["--timeout", "20", "--consultar-rrt-definitiva", numero])
        if self.show_browser_var.get():
            cmd.append("--visivel")
        self.pending_approval_number = numero
        self._start_process(
            "approval_consult",
            cmd,
            self._worker_env(include_credentials=True),
            f"Consultando RRT definitiva {numero} sem alterar dados...",
        )

    def run_approved_rrt_download(self, numero_rrt: str, destination: Path) -> None:
        if self.running:
            return
        if not self._runtime_ok(require_browser=True):
            return
        if not self.login_var.get().strip() or not self.password_var.get():
            messagebox.showwarning(APP_TITLE, "Informe login e senha para baixar o PDF oficial da RRT.")
            return
        try:
            cmd = project_worker_command(self.base_dir)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        cmd.extend(
            [
                "--timeout",
                "20",
                "--baixar-rrt-aprovada",
                numero_rrt,
                "--destino-rrt-pdf",
                str(destination),
            ]
        )
        if self.show_browser_var.get():
            cmd.append("--visivel")
        self._start_process(
            "approved_rrt_download",
            cmd,
            self._worker_env(include_credentials=True),
            f"Baixando PDF oficial da RRT aprovada {numero_rrt}...",
        )

    def _build_activity_state_for_item(self, item: Mapping[str, object]) -> Dict[str, Dict[str, Dict[str, object]]]:
        txt_path = self.base_dir / str(item.get("txt", ""))
        raw = parse_txt_values(txt_path)
        units = list(self.catalog.get("units", DEFAULT_UNITS) or DEFAULT_UNITS)
        state: Dict[str, Dict[str, Dict[str, object]]] = {"projeto": {}, "execucao": {}}
        for prefix in ("projeto", "execucao"):
            for entry in activity_slots(entries_for_prefix(prefix, raw=raw, base_dir=self.base_dir)):
                code = str(entry.get("code", ""))
                occurrence = int(entry.get("occurrence", 1) or 1)
                slot_id = str(entry.get("slot_id", "") or activity_slot_id(code, occurrence))
                key = code_to_key(prefix, code, occurrence)
                unit = raw.get(f"{key}_unidade", "") or str(entry.get("default_unit", "") or "m²")
                if unit and unit not in units:
                    units.append(unit)
                state[prefix][slot_id] = {
                    "code": code,
                    "occurrence": occurrence,
                    "max_occurrences": int(entry.get("max_occurrences", 1) or 1),
                    "label": str(entry.get("label", "")),
                    "selected": str_to_bool(raw.get(key, "nao")),
                    "quantity": raw.get(f"{key}_quantidade", ""),
                    "unit": unit,
                }
        return state

    def write_activity_overrides(self) -> Optional[Path]:
        if not self.activity_state or not self.manifest_items:
            return None
        payload: Dict[str, Dict[str, str]] = {}
        for item in self.manifest_items:
            nome_base = str(item.get("nome_base", ""))
            values: Dict[str, str] = {}
            for prefix in ("projeto", "execucao"):
                selected = 0
                for state in self.activity_state.get(nome_base, {}).get(prefix, {}).values():
                    code = str(state.get("code", ""))
                    occurrence = int(state.get("occurrence", 1) or 1)
                    key = code_to_key(prefix, code, occurrence)
                    if bool(state.get("selected", False)):
                        qty = str(state.get("quantity", "")).strip()
                        unit = str(state.get("unit", "")).strip()
                        if not qty or not unit:
                            raise ValueError(f"{nome_base}: informe quantidade e unidade para {code}.")
                        values[key] = "sim"
                        values[f"{key}_quantidade"] = qty
                        values[f"{key}_unidade"] = unit
                        selected += 1
                    else:
                        values[key] = "nao"
                        values[f"{key}_quantidade"] = ""
                        values[f"{key}_unidade"] = ""
                values[prefix] = "sim" if selected else "nao"
            payload[str(item.get("formulario_id", "") or nome_base)] = values
        CONFIG_DIR.mkdir(parents=True, exist_ok=True)
        OVERRIDES_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        self.append_log(f"Overrides de atividades gerados: {OVERRIDES_PATH}\n")
        return OVERRIDES_PATH

    def _schedule_queue_pump(self) -> None:
        self.root.after(100, self._pump_queue)

    def _pump_queue(self) -> None:
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "line":
                    line = str(payload)
                    self.process_output_lines.append(line)
                    self.process_output_lines = self.process_output_lines[-80:]
                    self.append_log(line)
                elif kind == "done":
                    code, proc_kind = payload  # type: ignore[misc]
                    self._handle_process_done(int(code), str(proc_kind))
                elif kind == "error":
                    self._set_running(False, "Erro.")
                    self.append_log(f"\nErro ao executar: {payload}\n")
                    messagebox.showerror(APP_TITLE, str(payload))
        except queue.Empty:
            pass
        self._schedule_queue_pump()

    def _latest_process_error(self, fallback: str) -> str:
        for line in reversed(self.process_output_lines):
            text = line.strip()
            if text and not set(text) <= {"=", "-"}:
                return f"{fallback}\n\nDetalhe: {text[:1000]}"
        return fallback

    def _latest_marker_path(self, marker: str) -> Optional[Path]:
        prefix = marker + "="
        for line in reversed(self.process_output_lines):
            text = line.strip()
            if text.startswith(prefix):
                return Path(text[len(prefix):].strip())
        return None

    def _handle_process_done(self, code: int, proc_kind: str) -> None:
        self._set_running(False, "Concluido." if code == 0 else "Concluido com erro.")
        self.append_log(f"\nProcesso finalizado com codigo {code}.\n")

        if proc_kind == "catalog":
            if code == 0:
                self.catalog = load_activity_catalog(self.base_dir)
                self._update_catalog_status()
                self.append_log(f"Catalogo local: {ACTIVITY_CACHE_PATH}\n")
                if self.manifest_items:
                    self.reload_activity_state()
                    self.validate_current_forms(show_dialog=False)
                messagebox.showinfo(APP_TITLE, "Login confirmado. O catalogo local foi mantido com seguranca.")
            else:
                messagebox.showerror(
                    APP_TITLE,
                    self._latest_process_error("Nao consegui atualizar o catalogo de atividades."),
                )
            return

        if proc_kind == "retification_consult":
            path = self._latest_marker_path("RETIFICATION_CONSULTATION_JSON")
            if code == 0 and path and path.is_file():
                snapshot = json.loads(path.read_text(encoding="utf-8"))
                if self.retification_window and self.retification_window.window.winfo_exists():
                    self.retification_window.load_snapshot(snapshot)
                self.append_log(f"Consulta de retificacao: {path}\n")
                messagebox.showinfo(APP_TITLE, "Consulta concluida sem alterar a RRT.")
            else:
                messagebox.showerror(APP_TITLE, self._latest_process_error("Nao consegui consultar a RRT."))
            return

        if proc_kind == "retification_inspection":
            path = self._latest_marker_path("RETIFICATION_INSPECTION_JSON")
            if code == 0 and path and path.is_file():
                snapshot = json.loads(path.read_text(encoding="utf-8"))
                if self.retification_window and self.retification_window.window.winfo_exists():
                    self.retification_window.load_snapshot(snapshot)
                self.append_log(f"Inspecao de retificacao: {path}\n")
                if str(snapshot.get("completude", "")).strip().lower() == "completa":
                    messagebox.showinfo(APP_TITLE, "Editor inspecionado. Atividades e descricao foram carregadas; nenhuma retificacao foi enviada.")
                else:
                    messagebox.showwarning(APP_TITLE, "Inspecao concluida, mas a ficha ficou parcial. Veja os avisos e debug no log.")
            else:
                messagebox.showerror(APP_TITLE, self._latest_process_error("Nao consegui inspecionar o editor da RRT."))
            return

        if proc_kind == "retification_execute":
            path = self._latest_marker_path("RETIFICATION_RESULT_JSON")
            if code == 0 and path and path.is_file():
                result = json.loads(path.read_text(encoding="utf-8"))
                self.append_log(f"Resultado da retificacao: {path}\n")
                if result.get("submitted") and result.get("confirmed"):
                    messagebox.showinfo(APP_TITLE, "Retificacao enviada. Confira o resultado no SICCAU e no Historico.")
                elif result.get("submitted"):
                    messagebox.showwarning(
                        APP_TITLE,
                        "O clique final foi realizado, mas o portal nao confirmou o resultado de forma inequivoca. "
                        "Confira a RRT no SICCAU antes de tentar novamente.",
                    )
                else:
                    messagebox.showinfo(APP_TITLE, "Teste seguro concluido. A retificacao ficou pronta, mas nao foi enviada.")
            else:
                messagebox.showerror(APP_TITLE, self._latest_process_error("Nao consegui executar a retificacao."))
            return

        if proc_kind == "approval_consult":
            path = self._latest_marker_path("APPROVAL_CONSULTATION_JSON")
            if code == 0 and path and path.is_file():
                result = json.loads(path.read_text(encoding="utf-8"))
                self.append_log(f"Consulta de RRT definitiva: {path}\n")
                state = str(result.get("approval_state", "indeterminada"))
                if state == "nao_aprovada":
                    messagebox.showinfo(APP_TITLE, "RRT ainda não foi aprovada")
                    return
                if state != "aprovada":
                    messagebox.showwarning(
                        APP_TITLE,
                        "Nao consegui identificar com seguranca se a RRT foi aprovada. Veja o log e confira no SICCAU.",
                    )
                    return
                messagebox.showinfo(APP_TITLE, "RRT já foi aprovada")
                numero = str(result.get("registered_rrt_number", "") or self.pending_approval_number).strip()
                self.output_dir.mkdir(parents=True, exist_ok=True)
                selected = filedialog.asksaveasfilename(
                    title="Salvar PDF oficial da RRT",
                    initialdir=str(self.output_dir),
                    initialfile=f"RRT_{numero or 'aprovada'}.pdf",
                    defaultextension=".pdf",
                    filetypes=[("Documento PDF", "*.pdf")],
                    confirmoverwrite=True,
                )
                if selected:
                    self.run_approved_rrt_download(self.pending_approval_number or numero, Path(selected))
            else:
                messagebox.showerror(APP_TITLE, self._latest_process_error("Nao consegui consultar a RRT definitiva."))
            return

        if proc_kind == "approved_rrt_download":
            path = self._latest_marker_path("APPROVED_RRT_PDF_JSON")
            if code == 0 and path and path.is_file():
                result = json.loads(path.read_text(encoding="utf-8"))
                pdf = Path(str(result.get("pdf_path", "") or ""))
                self.append_log(f"PDF oficial da RRT: {pdf}\n")
                messagebox.showinfo(APP_TITLE, f"PDF oficial salvo em:\n{pdf}")
            else:
                messagebox.showerror(APP_TITLE, self._latest_process_error("Nao consegui baixar o PDF oficial da RRT."))
            return

        if proc_kind == "validate":
            if self.manifest_path.exists():
                self.load_converted_forms()
                self.validate_current_forms(show_dialog=False)
                messagebox.showinfo(APP_TITLE, "Formularios convertidos. Confira o resumo e edite as atividades antes de executar.")
            elif code != 0:
                summary = self.summarize_latest_error() or "A validacao encontrou erro. Veja o log e ajuste os campos."
                messagebox.showerror(APP_TITLE, summary)
            return

        if proc_kind == "execute":
            if code == 0:
                self.open_latest_results()
            else:
                summary = self.summarize_latest_error() or "A execucao terminou com erro. Veja o log para detalhes."
                self.append_log("\nResumo do erro:\n" + summary + "\n")
                messagebox.showerror(APP_TITLE, summary)

    def load_converted_forms(self) -> None:
        try:
            data = json.loads(self.manifest_path.read_text(encoding="utf-8"))
        except Exception as exc:
            self.append_log(f"Nao consegui carregar manifesto de atividades: {exc}\n")
            return

        items = []
        for section in ("minimos", "simples"):
            values = data.get(section, [])
            if isinstance(values, list):
                items.extend(item for item in values if isinstance(item, dict))
        self.manifest_items = items
        self.reload_activity_state()
        self.refresh_file_list()
        self._update_action_states()
        self.append_log(f"Formularios carregados para validacao: {len(items)}.\n")

    def _capture_activity_state_by_origin(self) -> Dict[str, Dict[str, Dict[str, Dict[str, object]]]]:
        captured: Dict[str, Dict[str, Dict[str, Dict[str, object]]]] = {}
        for item in self.manifest_items:
            nome_base = str(item.get("nome_base", ""))
            origin = str(item.get("formulario_id", "") or Path(str(item.get("origem", ""))).name.lower())
            state = self.activity_state.get(nome_base)
            if origin and state:
                captured[origin] = copy.deepcopy(state)
        return captured

    @staticmethod
    def _merge_activity_state(
        current: Dict[str, Dict[str, Dict[str, object]]],
        preserved: Dict[str, Dict[str, Dict[str, object]]],
    ) -> None:
        for prefix in ("projeto", "execucao"):
            for code, saved in preserved.get(prefix, {}).items():
                if code in current.get(prefix, {}):
                    current[prefix][code].update(copy.deepcopy(saved))

    def reload_activity_state(self) -> None:
        preserved_by_origin = self.pending_activity_state_by_origin or self._capture_activity_state_by_origin()
        self.pending_activity_state_by_origin = {}
        self.catalog = load_activity_catalog(self.base_dir)
        self._update_catalog_status()
        self.activity_state = {}
        for item in self.manifest_items:
            nome_base = str(item.get("nome_base", "formulario"))
            state = self._build_activity_state_for_item(item)
            origin = str(item.get("formulario_id", "") or Path(str(item.get("origem", ""))).name.lower())
            if origin in preserved_by_origin:
                self._merge_activity_state(state, preserved_by_origin[origin])
            self.activity_state[nome_base] = state
        if self.activity_window:
            self._render_activity_editor()

    def open_activity_editor(self) -> None:
        if not self.manifest_items:
            messagebox.showwarning(APP_TITLE, "Clique em Validar antes de vincular atividades.")
            return
        if self.activity_window and self.activity_window.winfo_exists():
            self.activity_window.lift()
            return
        self.activity_window = tk.Toplevel(self.root)
        self.activity_window.title("Vincular Atividades")
        self.activity_window.geometry("1000x690")
        self.activity_window.minsize(840, 560)
        self.activity_window.configure(bg=DOC_BG)
        self.activity_window.protocol("WM_DELETE_WINDOW", self._close_activity_editor)
        header = ttk.Frame(self.activity_window, padding=10)
        header.pack(fill=X)
        ttk.Label(header, text="Atividades por formulário", style="Status.TLabel").pack(side=LEFT)
        ttk.Button(header, text="Salvar atividades", command=self.save_activity_editor).pack(side=RIGHT)
        self.activity_notebook = ttk.Notebook(self.activity_window)
        self.activity_notebook.pack(fill=BOTH, expand=True, padx=10, pady=(0, 10))
        self._render_activity_editor()

    def _render_activity_editor(self) -> None:
        if not self.activity_notebook:
            return
        for child in self.activity_notebook.winfo_children():
            child.destroy()
        self.activity_rows = {}
        units = list(self.catalog.get("units", DEFAULT_UNITS) or DEFAULT_UNITS)
        display_counts = self._activity_display_name_counts()
        for item in self.manifest_items:
            nome_base = str(item.get("nome_base", "formulario"))
            display_name = self._activity_display_name(item, display_counts)
            outer = ttk.Frame(self.activity_notebook, padding=8)
            self.activity_notebook.add(outer, text=display_name)
            ttk.Label(outer, text=f"{item.get('tipo', '')} | {item.get('original_path', item.get('origem', ''))}", style="Small.TLabel").pack(anchor="w", pady=(0, 6))
            inner_tabs = ttk.Notebook(outer)
            inner_tabs.pack(fill=BOTH, expand=True)
            self.activity_rows[nome_base] = {"projeto": [], "execucao": []}
            for prefix, title in (("projeto", "Projeto"), ("execucao", "Execução")):
                scroll = ScrollFrame(inner_tabs)
                inner_tabs.add(scroll, text=title)
                header = ttk.Frame(scroll.inner)
                header.grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 5))
                ttk.Label(header, text="Atividade").pack(side=LEFT)
                ttk.Label(header, text="Quantidade / Unidade").pack(side=RIGHT)
                for index, slot_id in enumerate(self.activity_state.get(nome_base, {}).get(prefix, {}), start=1):
                    state = self.activity_state[nome_base][prefix][slot_id]
                    row = ActivityRow(scroll.inner, prefix, slot_id, state, units, index, self._on_activity_change)
                    self.activity_rows[nome_base][prefix].append(row)

    def _on_activity_change(self) -> None:
        self.validate_current_forms(show_dialog=False)

    def save_activity_editor(self) -> None:
        self.validate_current_forms(show_dialog=False)
        try:
            self.write_activity_overrides()
        except Exception as exc:
            messagebox.showerror(APP_TITLE, str(exc))
            return
        messagebox.showinfo(APP_TITLE, "Atividades salvas. Confira o resumo antes de executar.")

    def _close_activity_editor(self) -> None:
        if self.activity_window and self.activity_window.winfo_exists():
            self.activity_window.destroy()
        self.activity_window = None
        self.activity_notebook = None
        self.activity_rows = {}

    def validate_current_forms(self, show_dialog: bool = False) -> bool:
        issues: List[Dict[str, str]] = []
        if not self.manifest_items:
            issues.append({"level": "erro", "form": "lote", "message": "Clique em Validar para converter os formulários antes de executar."})
        today = date.today()
        email_re = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
        display_counts = self._activity_display_name_counts()

        for item in self.manifest_items:
            nome = str(item.get("nome_base", "formulario"))
            display_name = self._activity_display_name(item, display_counts)
            tipo = str(item.get("tipo", "")).lower()
            raw = parse_txt_values(self.base_dir / str(item.get("txt", "")))

            required = dict(REQUIRED_LABELS)
            if tipo == "minimo":
                required["area_total_m2"] = "Área total em m²"
            if str_to_bool(raw.get("contratante_cadastrado_cau", "")):
                for key in [
                    "contratante_email",
                    "contratante_tel",
                    "tipo_contratante",
                    "contratante_cep",
                    "contratante_tipo_logradouro",
                    "contratante_logradouro",
                    "contratante_numero",
                    "contratante_bairro",
                    "contratante_cidade",
                    "contratante_uf",
                ]:
                    required.pop(key, None)
            for key, label in required.items():
                if not str(raw.get(key, "")).strip():
                    issues.append({"level": "erro", "form": display_name, "message": f"{label} está vazio."})

            cnpj_digits = only_digits(raw.get("contratante_cnpj", ""))
            if cnpj_digits and len(cnpj_digits) not in {11, 14}:
                issues.append({"level": "erro", "form": display_name, "message": "CPF/CNPJ do contratante deve ter 11 ou 14 dígitos."})
            if raw.get("contratante_email") and not email_re.match(raw.get("contratante_email", "")):
                issues.append({"level": "erro", "form": display_name, "message": "E-mail do contratante parece inválido."})
            for key, label in [("contratante_cep", "CEP do contratante"), ("obra_cep", "CEP da obra")]:
                digits = only_digits(raw.get(key, ""))
                if digits and len(digits) != 8:
                    issues.append({"level": "erro", "form": display_name, "message": f"{label} deve ter 8 dígitos."})
            for key, label in [("contratante_tel", "Telefone do contratante"), ("obra_telefone", "Telefone da obra")]:
                digits = only_digits(raw.get(key, ""))
                if digits and len(digits) < 8:
                    issues.append({"level": "erro", "form": display_name, "message": f"{label} parece curto demais."})

            for key, label in [("data_celebracao", "Data de celebração"), ("data_inicio", "Data de início"), ("previsao_termino", "Previsão de término")]:
                parsed = parse_br_date(raw.get(key, ""))
                if not parsed:
                    issues.append({"level": "erro", "form": display_name, "message": f"{label} deve estar no formato dd/mm/aaaa."})
                elif parsed < today:
                    issues.append({"level": "erro", "form": display_name, "message": f"{label} não pode ser anterior a hoje."})

            if tipo == "minimo":
                try:
                    area = float(str(raw.get("area_total_m2", "")).replace(",", "."))
                    if area > 70:
                        issues.append({"level": "erro", "form": display_name, "message": "RRT mínimo exige área total menor ou igual a 70 m²."})
                except Exception:
                    issues.append({"level": "erro", "form": display_name, "message": "Área total do RRT mínimo deve ser numérica."})

            selected_total = 0
            for prefix, title in (("projeto", "Projeto"), ("execucao", "Execução")):
                for state in self.activity_state.get(nome, {}).get(prefix, {}).values():
                    if bool(state.get("selected", False)):
                        code = str(state.get("code", ""))
                        occurrence = int(state.get("occurrence", 1) or 1)
                        display_code = code if occurrence <= 1 else f"{code} ({occurrence}a ocorrencia)"
                        selected_total += 1
                        if not str(state.get("quantity", "")).strip():
                            issues.append({"level": "erro", "form": display_name, "message": f"{title} {display_code}: informe quantidade."})
                        if not str(state.get("unit", "")).strip():
                            issues.append({"level": "erro", "form": display_name, "message": f"{title} {display_code}: informe unidade."})
            if selected_total == 0:
                issues.append({"level": "erro", "form": display_name, "message": "Escolha ao menos uma atividade em Vincular Atividades."})
            elif not bool(item.get("atividades_no_word", True)):
                issues.append({"level": "aviso", "form": display_name, "message": "Formulário limpo: atividades serão usadas a partir do EXE."})

        self.validation_issues = issues
        self._render_validation_summary()
        has_errors = any(issue["level"] == "erro" for issue in issues)
        self.validation_ready = bool(self.manifest_items) and not has_errors
        self._update_action_states()
        self.refresh_file_list()
        if show_dialog and has_errors:
            messagebox.showerror(APP_TITLE, "Corrija os erros no resumo de validação antes de executar.")
        return not has_errors

    def planned_rrt_count(self) -> int:
        total = 0
        for item in self.manifest_items:
            nome = str(item.get("nome_base", ""))
            if str(item.get("tipo", "")).lower() == "minimo":
                total += 1
                continue
            state = self.activity_state.get(nome, {})
            if any(bool(value.get("selected", False)) for value in state.get("projeto", {}).values()):
                total += 1
            if any(bool(value.get("selected", False)) for value in state.get("execucao", {}).values()):
                total += 1
        return total

    def _render_validation_summary(self) -> None:
        if not self.validation_issues:
            total = len(self.manifest_items)
            self.validation_status_var.set(f"OK para executar: {total} formulário(s) validado(s).")
            self._set_validation_lines([("ok", "Nenhum erro encontrado. Confira as atividades e clique em Executar.")])
            return
        errors = sum(1 for issue in self.validation_issues if issue["level"] == "erro")
        warnings = sum(1 for issue in self.validation_issues if issue["level"] == "aviso")
        self.validation_status_var.set(f"{errors} erro(s), {warnings} aviso(s).")
        lines: List[Tuple[str, str]] = []
        for issue in self.validation_issues:
            tag = "erro" if issue["level"] == "erro" else "aviso"
            prefix = "ERRO" if tag == "erro" else "AVISO"
            lines.append((tag, f"{prefix} | {issue['form']}: {issue['message']}"))
        self._set_validation_lines(lines)

    def latest_result_file(self) -> Optional[Path]:
        if not self.output_dir.exists():
            return None
        candidates = [
            p for p in self.output_dir.glob("resultado_lote_*.json")
            if p.is_file() and p.stat().st_mtime >= self.run_started_at - 2
        ]
        if not candidates:
            return None
        return max(candidates, key=lambda p: p.stat().st_mtime)

    def collect_result_pdfs(self, result_file: Path) -> List[Path]:
        try:
            data = json.loads(result_file.read_text(encoding="utf-8"))
        except Exception:
            return []
        pdfs: List[Path] = []
        for resultado in data.get("resultados", []):
            for item in resultado.get("itens", []):
                boleto = item.get("boleto_pdf")
                if boleto:
                    path = Path(boleto)
                    if path.exists():
                        pdfs.append(path)
        return pdfs

    def summarize_latest_error(self) -> str:
        result_file = self.latest_result_file()
        if not result_file:
            return ""
        try:
            data = json.loads(result_file.read_text(encoding="utf-8"))
        except Exception:
            return ""
        lines = [f"Resumo: {result_file}"]
        for resultado in data.get("resultados", []):
            nome = resultado.get("nome_base", "formulario")
            for item in resultado.get("itens", []):
                if item.get("sucesso"):
                    continue
                msg = str(item.get("mensagem", "")).strip()
                debug = item.get("debug_path")
                if msg:
                    lines.append(f"{nome}: {msg[:900]}")
                if debug:
                    lines.append(f"Debug: {debug}")
                return "\n".join(lines)
        return "\n".join(lines) if len(lines) > 1 else ""

    def open_latest_results(self) -> None:
        result_file = self.latest_result_file()
        pdfs = self.collect_result_pdfs(result_file) if result_file else []
        if result_file:
            self.append_log(f"Resumo do lote: {result_file}\n")
        if pdfs:
            self.append_log("Boletos gerados:\n")
            for pdf in pdfs:
                self.append_log(f"  - {pdf}\n")
        self.open_output_dir(select_path=pdfs[0] if len(pdfs) == 1 else None)

    def open_output_dir(self, select_path: Optional[Path] = None) -> None:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        try:
            if os.name == "nt" and select_path and select_path.exists():
                subprocess.Popen(["explorer.exe", f"/select,{select_path}"], creationflags=CREATE_NO_WINDOW)
            elif os.name == "nt":
                os.startfile(str(self.output_dir))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(self.output_dir)])
        except Exception as exc:
            messagebox.showwarning(APP_TITLE, f"Nao consegui abrir a pasta de saida:\n{exc}")

    def _check_writable_dir(self, path: Path) -> Tuple[str, str]:
        try:
            path.mkdir(parents=True, exist_ok=True)
            test = path / f".doc_rrt_write_test_{int(time.time() * 1000)}.tmp"
            test.write_text("ok", encoding="utf-8")
            test.unlink(missing_ok=True)
            return "OK", str(path)
        except Exception as exc:
            return "ERRO", f"{path} | {exc}"

    def _package_check_rows(self) -> List[Tuple[str, str, str]]:
        rows: List[Tuple[str, str, str]] = []

        def add(name: str, ok: bool, detail: object) -> None:
            rows.append((name, "OK" if ok else "ERRO", str(detail)))

        base = app_base_dir()
        system = app_system_dir()
        add("Pasta do programa", base.is_dir(), base)
        add("Pasta Sistema", system.is_dir(), system)
        add("Worker rrt_worker.exe", app_worker_path().is_file() if getattr(sys, "frozen", False) else True, app_worker_path() if getattr(sys, "frozen", False) else "modo Python")
        add("Chromium Playwright", app_browser_dir().is_dir() and any(app_browser_dir().glob("chromium-*/chrome-win64/chrome.exe")), app_browser_dir())
        add("Catalogo de atividades", app_resource_path("activity_catalog.json").is_file(), app_resource_path("activity_catalog.json"))
        add("Modelo TXT simples", app_resource_path("modelo_rrt_simples.txt").is_file(), app_resource_path("modelo_rrt_simples.txt"))
        add("Modelo TXT minimo", app_resource_path("modelo_rrt_minimo.txt").is_file(), app_resource_path("modelo_rrt_minimo.txt"))
        add("Modelo Word simples", (app_models_dir() / "formulario_rrt_simples_exemplo_limpo.docx").is_file(), app_models_dir() / "formulario_rrt_simples_exemplo_limpo.docx")
        add("Modelo Word minimo", (app_models_dir() / "formulario_rrt_minimo_exemplo_limpo.docx").is_file(), app_models_dir() / "formulario_rrt_minimo_exemplo_limpo.docx")
        for label, path in [
            ("Entrada gravavel", app_input_dir()),
            ("Saida gravavel", app_output_dir()),
            ("Logs gravavel", app_logs_dir()),
            ("Historico de formularios gravavel", app_created_forms_history_dir()),
            ("Descritivos gravavel", app_descriptions_dir()),
            ("AppData gravavel", CONFIG_DIR),
        ]:
            status, detail = self._check_writable_dir(path)
            rows.append((label, status, detail))
        rows.append(("Login salvo", "OK" if self.login_var.get().strip() else "AVISO", "configurado" if self.login_var.get().strip() else "login ainda nao salvo"))
        rows.append(("Chave OpenAI", "OK" if (has_saved_openai_key() or available_api_key()) else "AVISO", "salva/env detectada" if (has_saved_openai_key() or available_api_key()) else "nao configurada"))
        try:
            cmd = project_worker_command(self.base_dir) + ["--help"]
            completed = subprocess.run(
                cmd,
                cwd=str(self.base_dir),
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=12,
                creationflags=CREATE_NO_WINDOW,
            )
            add("Worker --help", completed.returncode == 0, f"codigo {completed.returncode}")
        except Exception as exc:
            add("Worker --help", False, exc)
        for issue in runtime_integrity_issues(require_worker=True, require_browser=True):
            rows.append(("Integridade portátil", "ERRO", issue))
        return rows

    def open_package_check_window(self) -> None:
        rows = self._package_check_rows()
        window = tk.Toplevel(self.root)
        window.title("Verificar instalação")
        window.geometry("920x520")
        window.minsize(760, 420)
        window.configure(bg=DOC_BG)
        tree = ttk.Treeview(window, columns=("status", "detail"), show="tree headings", height=18)
        tree.heading("#0", text="Item")
        tree.heading("status", text="Status")
        tree.heading("detail", text="Detalhe")
        tree.column("#0", width=230, stretch=False)
        tree.column("status", width=80, stretch=False)
        tree.column("detail", width=620, stretch=True)
        tree.pack(fill=BOTH, expand=True, padx=12, pady=12)
        for name, status, detail in rows:
            tree.insert("", END, text=name, values=(status, detail))
        footer = ttk.Frame(window, padding=(12, 0, 12, 12))
        footer.pack(fill=X)
        errors = sum(1 for _name, status, _detail in rows if status == "ERRO")
        warnings = sum(1 for _name, status, _detail in rows if status == "AVISO")
        ttk.Label(footer, text=f"{errors} erro(s), {warnings} aviso(s).", style="Status.TLabel").pack(side=LEFT)
        ttk.Button(footer, text="Atualizar", command=lambda: (window.destroy(), self.open_package_check_window())).pack(side=RIGHT)

    def open_history_window(self) -> None:
        window = tk.Toplevel(self.root)
        window.title("Histórico de emissões e retificações")
        window.geometry("1080x520")
        window.minsize(820, 380)
        window.configure(bg=DOC_BG)

        toolbar = ttk.Frame(window, padding=10)
        toolbar.pack(fill=X)
        filters = ttk.Frame(window, padding=(10, 0, 10, 8))
        filters.pack(fill=X)
        search_var = StringVar(value="")
        status_filter_var = StringVar(value="todos")
        type_filter_var = StringVar(value="todos")
        ttk.Label(filters, text="Buscar").pack(side=LEFT)
        ttk.Entry(filters, textvariable=search_var, width=34).pack(side=LEFT, padx=(6, 14))
        ttk.Label(filters, text="Status").pack(side=LEFT)
        ttk.Combobox(
            filters,
            textvariable=status_filter_var,
            values=["todos", "completed", "failed_before_submit", "uncertain", "running"],
            state="readonly",
            width=20,
        ).pack(side=LEFT, padx=(6, 14))
        ttk.Label(filters, text="Operação").pack(side=LEFT)
        ttk.Combobox(
            filters,
            textvariable=type_filter_var,
            values=["todos", "emissao", "retificacao", "consulta_retificacao", "consulta_rrt_definitiva", "download_rrt_definitiva"],
            state="readonly",
            width=24,
        ).pack(side=LEFT, padx=(6, 0))
        tree = ttk.Treeview(
            window,
            columns=("type", "flow", "status", "rrt", "start", "origin"),
            show="headings",
            height=18,
        )
        for key, title, width in [
            ("type", "Operação", 90),
            ("flow", "Fluxo", 85),
            ("status", "Status", 130),
            ("rrt", "Número RRT", 130),
            ("start", "Início", 135),
            ("origin", "Origem", 430),
        ]:
            tree.heading(key, text=title)
            tree.column(key, width=width, stretch=key == "origin")
        tree.pack(fill=BOTH, expand=True, padx=10, pady=(0, 10))

        def reload_rows() -> None:
            tree.delete(*tree.get_children())
            query = search_var.get().strip().lower()
            wanted_status = status_filter_var.get().strip()
            wanted_type = type_filter_var.get().strip()
            for row in list_operations(1000):
                operation_label = {
                    "consulta_aprovacao": "consulta_rrt_definitiva",
                    "download_rrt_aprovada": "download_rrt_definitiva",
                }.get(str(row.get("tipo_operacao", "")), str(row.get("tipo_operacao", "")))
                status = str(row.get("status", "") or "")
                if wanted_status != "todos" and status != wanted_status:
                    continue
                if wanted_type != "todos" and operation_label != wanted_type:
                    continue
                searchable = " ".join(
                    str(value or "")
                    for value in [
                        operation_label,
                        row.get("fluxo", ""),
                        status,
                        row.get("numero_rrt", ""),
                        row.get("inicio", ""),
                        row.get("origem", ""),
                        row.get("formulario_id", ""),
                        row.get("resultado_json", ""),
                        row.get("artifacts_json", ""),
                    ]
                ).lower()
                if query and query not in searchable:
                    continue
                tree.insert(
                    "",
                    END,
                    iid=str(row["id"]),
                    values=(
                        operation_label,
                        row.get("fluxo", ""),
                        status,
                        row.get("numero_rrt", ""),
                        row.get("inicio", ""),
                        row.get("origem", ""),
                    ),
                )

        def selected_row() -> Optional[dict]:
            selection = tree.selection()
            if not selection:
                messagebox.showwarning(APP_TITLE, "Selecione um item do histórico.")
                return None
            operation_id = int(selection[0])
            return next((row for row in list_operations(1000) if int(row["id"]) == operation_id), None)

        def artifacts(row: Mapping[str, object]) -> Dict[str, object]:
            try:
                data = json.loads(str(row.get("artifacts_json", "") or "{}"))
                return dict(data) if isinstance(data, Mapping) else {}
            except Exception:
                return {}

        def record_path(row: Mapping[str, object]) -> str:
            saved = artifacts(row)
            return str(saved.get("rrt_txt_cliente", "") or saved.get("rrt_txt_central", "") or "")

        def pdf_path(row: Mapping[str, object]) -> str:
            saved = artifacts(row)
            return str(saved.get("pdf_pasta_cliente", "") or saved.get("pdf_central", "") or "")

        def open_path(value: str, *, parent: bool = False) -> None:
            path = Path(str(value or ""))
            if parent and path.is_file():
                path = path.parent
            if not path.exists():
                messagebox.showwarning(APP_TITLE, f"Caminho não encontrado:\n{path}")
                return
            try:
                os.startfile(str(path))  # type: ignore[attr-defined]
            except Exception as exc:
                messagebox.showwarning(APP_TITLE, str(exc))

        def open_origin() -> None:
            row = selected_row()
            if row:
                open_path(str(row.get("origem", "")), parent=True)

        def open_json() -> None:
            row = selected_row()
            if row:
                open_path(str(row.get("resultado_json", "")))

        def open_record() -> None:
            row = selected_row()
            if row:
                value = record_path(row)
                if not value:
                    messagebox.showwarning(APP_TITLE, "Esta operacao ainda nao possui ficha TXT de RRT.")
                    return
                open_path(value)

        def open_pdf() -> None:
            row = selected_row()
            if row:
                value = pdf_path(row)
                if not value:
                    messagebox.showwarning(APP_TITLE, "Esta operacao ainda nao possui boleto/PDF registrado.")
                    return
                open_path(value)

        def retify_selected() -> None:
            row = selected_row()
            if not row:
                return
            numero = str(row.get("numero_rrt", "") or "").strip()
            if not numero:
                messagebox.showwarning(APP_TITLE, "Esta operacao nao possui numero de RRT capturado.")
                return
            self.open_retification_window(numero, record_path(row))

        def consult_approval_selected() -> None:
            row = selected_row()
            if not row:
                return
            numero = str(row.get("numero_rrt", "") or "").strip()
            if not numero:
                messagebox.showwarning(APP_TITLE, "Esta operacao nao possui numero de RRT capturado.")
                return
            self.consult_approval(numero)

        def rerun_failure_selected() -> None:
            row = selected_row()
            if not row:
                return
            if str(row.get("tipo_operacao", "")) != "emissao":
                messagebox.showwarning(APP_TITLE, "Reexecucao automatica esta disponivel apenas para emissao.")
                return
            if str(row.get("status", "")) != "failed_before_submit":
                messagebox.showwarning(
                    APP_TITLE,
                    "Somente falhas comprovadamente anteriores ao envio podem ser reexecutadas por este botao.",
                )
                return
            self.rerun_failed_history_row(row)

        def checked() -> None:
            row = selected_row()
            if not row:
                return
            if str(row.get("status", "")) not in {"running", "uncertain"}:
                messagebox.showwarning(APP_TITLE, "Somente resultados incertos precisam de conferência manual.")
                return
            if not messagebox.askyesno(APP_TITLE, "Confirmar que este resultado foi conferido manualmente no SICCAU?"):
                return
            mark_checked(int(row["id"]))
            reload_rows()

        for variable in (search_var, status_filter_var, type_filter_var):
            variable.trace_add("write", lambda *_: reload_rows())

        ttk.Button(toolbar, text="Abrir pasta do cliente", command=open_origin).pack(side=LEFT)
        ttk.Button(toolbar, text="Abrir saída", command=self.open_output_dir).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Abrir ficha TXT", command=open_record).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Abrir boleto/PDF", command=open_pdf).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Abrir JSON", command=open_json).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Retificar selecionada", command=retify_selected).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Reexecutar falha", command=rerun_failure_selected).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Consultar RRT Definitiva", command=consult_approval_selected).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Conferido no SICCAU", command=checked).pack(side=LEFT, padx=(8, 0))
        ttk.Button(toolbar, text="Atualizar", command=reload_rows).pack(side=LEFT, padx=(8, 0))
        reload_rows()

    def on_close(self) -> None:
        if self.running:
            if not messagebox.askyesno(APP_TITLE, "A automacao ainda esta rodando. Deseja fechar a interface mesmo assim?"):
                return
        try:
            save_config(self.login_var.get())
        except Exception:
            pass
        self._save_password_if_requested()
        self._close_activity_editor()
        if self.form_creator_window:
            self.form_creator_window.close()
        if self.descritivo_window and self.descritivo_window.window.winfo_exists():
            self.descritivo_window.window.destroy()
        if self.calculo_mezanino_window and self.calculo_mezanino_window.window.winfo_exists():
            self.calculo_mezanino_window.close()
        if self.memorial_calculo_window and self.memorial_calculo_window.window.winfo_exists():
            self.memorial_calculo_window.close()
        if self.retification_window:
            self.retification_window.close()
        self.root.destroy()


def main() -> int:
    root = Tk()
    RrtGui(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
