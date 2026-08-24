# -*- coding: utf-8 -*-
"""Tkinter interface for Anti-chamas documentation inside DOC Assistente."""
from __future__ import annotations

import math
import os
import queue
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from antichamas_generator import (
    AntiChamasError,
    default_antichamas_activity_values,
    generate_antichamas_documents,
    load_rrt_common_fields,
)
from activity_catalog import DEFAULT_UNITS, activity_slots, code_to_key, entries_for_prefix, load_activity_catalog
from app_runtime import (
    app_antichamas_output_dir,
    app_antichamas_templates_dir,
    app_nr_signature_dir,
    app_system_dir,
)
from atualizar_txt_por_word import read_word_form
from siccau_password_store import has_saved_siccau_password, load_siccau_password


NAVY = "#123a5a"
NAVY_DARK = "#0d2c45"
ORANGE = "#f28c28"
BG = "#f4f7fb"
PANEL = "#ffffff"
TEXT = "#203040"
MUTED = "#607080"
CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
CONFIG_PATH = CONFIG_DIR / "config.json"


def _logo_path() -> Path | None:
    candidates = [
        app_system_dir() / "assets" / "logo_doc.png",
        Path(__file__).resolve().parent / "assets" / "logo_doc.png",
    ]
    for path in candidates:
        if path.is_file():
            return path
    return None


def _open_path(path: Path) -> None:
    if path.exists():
        os.startfile(str(path))


def _default_signature() -> Path:
    return app_nr_signature_dir() / "assinatura.jpg"


def _saved_login() -> str:
    try:
        if CONFIG_PATH.is_file():
            import json

            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return str(data.get("login", "") or "").strip()
    except Exception:
        pass
    return ""


def _saved_password() -> str:
    try:
        return load_siccau_password() if has_saved_siccau_password() else ""
    except Exception:
        return ""


class AntiChamasGui:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DOC Assistente - Anti-chamas")
        self.root.geometry("1180x790")
        self.root.minsize(980, 680)

        today = datetime.now().strftime("%d/%m/%Y")
        self.vars: dict[str, tk.StringVar] = {
            "formulario_rrt_path": tk.StringVar(),
            "assinatura_path": tk.StringVar(value=str(_default_signature())),
            "rrt_comprovante_extemporaneo_path": tk.StringVar(),
            "evento": tk.StringVar(),
            "local": tk.StringVar(),
            "logradouro": tk.StringVar(),
            "bairro": tk.StringVar(),
            "cidade": tk.StringVar(value="Sao Paulo"),
            "uf": tk.StringVar(value="SP"),
            "cep": tk.StringVar(),
            "empresa": tk.StringVar(),
            "cnpj": tk.StringVar(),
            "montagem_periodo": tk.StringVar(),
            "evento_periodo": tk.StringVar(),
            "desmontagem_periodo": tk.StringVar(),
            "periodo_resumido": tk.StringVar(),
            "materiais": tk.StringVar(),
            "area_cobertura": tk.StringVar(),
            "produto_utilizado": tk.StringVar(),
            "quantidade_produto": tk.StringVar(),
            "nota_fiscal": tk.StringVar(),
            "numero_certificado": tk.StringVar(),
            "validade": tk.StringVar(),
            "data_emissao": tk.StringVar(value=today),
            "rrt": tk.StringVar(),
            "processo_contru": tk.StringVar(),
            "output_dir": tk.StringVar(value=str(app_antichamas_output_dir())),
            "cau_login": tk.StringVar(value=_saved_login()),
            "cau_password": tk.StringVar(value=_saved_password()),
            "rrt_timeout": tk.StringVar(value="20"),
        }
        self.doc_vars: dict[str, tk.BooleanVar] = {
            "rrt_antichamas": tk.BooleanVar(value=True),
            "ignifugacao": tk.BooleanVar(value=True),
            "anexo_q": tk.BooleanVar(value=True),
            "certificado": tk.BooleanVar(value=True),
            "materiais": tk.BooleanVar(value=True),
        }
        self.tratamento_var = tk.BooleanVar(value=True)
        self.rrt_visivel_var = tk.BooleanVar(value=False)
        self.show_password_var = tk.BooleanVar(value=False)
        self.activity_values: dict[str, str] = default_antichamas_activity_values("")
        self.activity_status_var = tk.StringVar(value="Atividades padrao: 2.1.3 e 2.5.5.")
        self.status_var = tk.StringVar(value="Preencha os dados e gere os documentos.")
        self.summary_var = tk.StringVar(value="0 documentos gerados")
        self.logo_image: tk.PhotoImage | None = None
        self._queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._thread: threading.Thread | None = None

        self._build_ui()
        self.root.after(150, self._drain_queue)

    def _build_ui(self) -> None:
        self.root.configure(bg=BG)
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Main.TFrame", background=BG)
        style.configure("Panel.TFrame", background=PANEL)
        style.configure("Header.TLabel", background=NAVY, foreground="white", font=("Segoe UI", 20, "bold"))
        style.configure("HeaderSub.TLabel", background=NAVY, foreground="#dfeaf3", font=("Segoe UI", 10))
        style.configure("Section.TLabelframe", background=BG, bordercolor="#d8e1ea")
        style.configure("Section.TLabelframe.Label", background=BG, foreground=NAVY, font=("Segoe UI", 10, "bold"))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Muted.TLabel", background=BG, foreground=MUTED)
        style.configure("Status.TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 10, "bold"))

        header = tk.Frame(self.root, bg=NAVY, height=110)
        header.pack(fill="x")
        header.pack_propagate(False)
        logo = _logo_path()
        if logo:
            try:
                image = tk.PhotoImage(file=str(logo))
                try:
                    self.root.iconphoto(False, image)
                except tk.TclError:
                    pass
                factor = max(1, math.ceil(max(image.width() / 120, image.height() / 70)))
                self.logo_image = image.subsample(factor, factor)
                tk.Label(header, image=self.logo_image, bg=NAVY).pack(side="left", padx=(22, 14))
            except tk.TclError:
                self.logo_image = None
        title = tk.Frame(header, bg=NAVY)
        title.pack(side="left", fill="both", expand=True, pady=18)
        ttk.Label(title, text="Anti-chamas", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            title,
            text="Anexo Q/CMAR, atestados e certificado antichamas prontos para assinatura digital.",
            style="HeaderSub.TLabel",
        ).pack(anchor="w", pady=(4, 0))
        tk.Label(header, textvariable=self.summary_var, bg=NAVY_DARK, fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=8).pack(side="right", padx=22)

        outer = ttk.Frame(self.root, style="Main.TFrame")
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        content = ttk.Frame(canvas, style="Main.TFrame", padding=18)
        window_id = canvas.create_window((0, 0), window=content, anchor="nw")

        def _configure_content(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _configure_canvas(event) -> None:
            canvas.itemconfigure(window_id, width=event.width)

        content.bind("<Configure>", _configure_content)
        canvas.bind("<Configure>", _configure_canvas)
        canvas.bind_all("<MouseWheel>", lambda event: canvas.yview_scroll(int(-1 * (event.delta / 120)), "units"))

        content.columnconfigure(0, weight=1)
        content.columnconfigure(1, weight=1)

        source_box = ttk.LabelFrame(content, text="1. Fonte e assinatura", style="Section.TLabelframe", padding=12)
        source_box.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        source_box.columnconfigure(1, weight=1)
        ttk.Label(source_box, text="Formulario RRT Word").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(source_box, textvariable=self.vars["formulario_rrt_path"]).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(source_box, text="Escolher", command=self.choose_rrt_form).grid(row=0, column=2, padx=(8, 0), pady=4)
        ttk.Button(source_box, text="Carregar dados", command=self.load_rrt_form).grid(row=0, column=3, padx=(8, 0), pady=4)
        ttk.Label(source_box, text="Assinatura").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(source_box, textvariable=self.vars["assinatura_path"]).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(source_box, text="Escolher", command=self.choose_signature).grid(row=1, column=2, padx=(8, 0), pady=4)
        ttk.Label(source_box, text="Login CAU").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(source_box, textvariable=self.vars["cau_login"]).grid(row=2, column=1, sticky="ew", pady=4)
        ttk.Label(source_box, text="Senha CAU").grid(row=3, column=0, sticky="w", padx=(0, 8), pady=4)
        self.password_entry = ttk.Entry(source_box, textvariable=self.vars["cau_password"], show="*")
        self.password_entry.grid(row=3, column=1, sticky="ew", pady=4)
        ttk.Checkbutton(
            source_box,
            text="Mostrar senha",
            variable=self.show_password_var,
            command=self._update_password_visibility,
        ).grid(row=3, column=2, sticky="w", padx=(8, 0), pady=4)
        ttk.Checkbutton(
            source_box,
            text="Abrir navegador visivel ao emitir RRT",
            variable=self.rrt_visivel_var,
        ).grid(row=3, column=3, sticky="w", padx=(8, 0), pady=4)
        ttk.Label(source_box, text="Comprovante RRT extemporanea").grid(row=4, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(source_box, textvariable=self.vars["rrt_comprovante_extemporaneo_path"]).grid(row=4, column=1, sticky="ew", pady=4)
        ttk.Button(source_box, text="Escolher", command=self.choose_extemporaneous_proof).grid(row=4, column=2, padx=(8, 0), pady=4)
        ttk.Label(source_box, text="Obrigatorio quando a data de inicio ja passou; maximo 2 MB.", style="Muted.TLabel").grid(
            row=4, column=3, sticky="w", padx=(8, 0), pady=4
        )
        ttk.Label(source_box, text="Timeout RRT (min)").grid(row=5, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(source_box, textvariable=self.vars["rrt_timeout"], width=8).grid(row=5, column=1, sticky="w", pady=4)
        ttk.Label(
            source_box,
            text="Os dados comuns do formulario RRT preenchem endereco, empresa/CNPJ e periodos. Se Emitir RRT Anti-chamas estiver marcado, o programa cria a RRT real antes dos documentos e usa o numero capturado no boleto.",
            style="Muted.TLabel",
            wraplength=860,
        ).grid(row=6, column=0, columnspan=4, sticky="w", pady=(6, 0))

        event_box = ttk.LabelFrame(content, text="2. Evento e local", style="Section.TLabelframe", padding=12)
        event_box.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        event_box.columnconfigure(1, weight=1)
        event_box.columnconfigure(3, weight=1)
        self._entry(event_box, 0, 0, "Evento", "evento")
        self._entry(event_box, 0, 2, "Local", "local")
        self._entry(event_box, 1, 0, "Logradouro", "logradouro")
        self._entry(event_box, 1, 2, "Bairro", "bairro")
        self._entry(event_box, 2, 0, "Cidade", "cidade")
        self._entry(event_box, 2, 2, "UF", "uf")
        self._entry(event_box, 3, 0, "CEP", "cep")
        self._entry(event_box, 3, 2, "Processo CONTRU", "processo_contru")

        company_box = ttk.LabelFrame(content, text="3. Empresa e datas", style="Section.TLabelframe", padding=12)
        company_box.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        company_box.columnconfigure(1, weight=1)
        company_box.columnconfigure(3, weight=1)
        self._entry(company_box, 0, 0, "Empresa/responsavel montagem", "empresa")
        self._entry(company_box, 0, 2, "CNPJ", "cnpj")
        self._entry(company_box, 1, 0, "Montagem", "montagem_periodo")
        self._entry(company_box, 1, 2, "Realizacao do evento", "evento_periodo")
        self._entry(company_box, 2, 0, "Desmontagem", "desmontagem_periodo")
        self._entry(company_box, 2, 2, "Periodo resumido", "periodo_resumido")
        self._entry(company_box, 3, 0, "Data emissao", "data_emissao")
        self._entry(company_box, 3, 2, "Validade", "validade")

        product_box = ttk.LabelFrame(content, text="4. Produto e RRT", style="Section.TLabelframe", padding=12)
        product_box.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(0, 12))
        product_box.columnconfigure(1, weight=1)
        product_box.columnconfigure(3, weight=1)
        self._entry(product_box, 0, 0, "Materiais", "materiais")
        self._entry(product_box, 0, 2, "Area cobertura", "area_cobertura")
        self._entry(product_box, 1, 0, "Produto utilizado", "produto_utilizado")
        self._entry(product_box, 1, 2, "Quantidade", "quantidade_produto")
        self._entry(product_box, 2, 0, "Nota fiscal", "nota_fiscal")
        self._entry(product_box, 2, 2, "RRT/ART", "rrt")
        self._entry(product_box, 3, 0, "N. certificado", "numero_certificado")
        ttk.Checkbutton(product_box, text="Materiais receberam tratamento de ignifugacao", variable=self.tratamento_var).grid(row=3, column=2, columnspan=2, sticky="w", pady=4)

        docs_box = ttk.LabelFrame(content, text="5. Documentos", style="Section.TLabelframe", padding=12)
        docs_box.grid(row=4, column=0, sticky="nsew", padx=(0, 8), pady=(0, 12))
        ttk.Checkbutton(docs_box, text="Emitir RRT Anti-chamas no CAU", variable=self.doc_vars["rrt_antichamas"]).pack(anchor="w")
        ttk.Button(docs_box, text="Vincular atividades RRT...", command=self.open_activity_editor).pack(anchor="w", pady=(6, 0))
        ttk.Label(docs_box, textvariable=self.activity_status_var, style="Muted.TLabel", wraplength=440).pack(anchor="w", pady=(4, 8))
        ttk.Checkbutton(docs_box, text="Atestado de Ignifugacao", variable=self.doc_vars["ignifugacao"]).pack(anchor="w")
        ttk.Checkbutton(docs_box, text="Anexo Q / CMAR", variable=self.doc_vars["anexo_q"]).pack(anchor="w", pady=(4, 0))
        ttk.Checkbutton(docs_box, text="Certificado Antichamas", variable=self.doc_vars["certificado"]).pack(anchor="w", pady=(4, 0))
        ttk.Checkbutton(docs_box, text="Atestado Materiais e Acabamento", variable=self.doc_vars["materiais"]).pack(anchor="w", pady=(4, 0))
        ttk.Label(docs_box, text="Se o campo RRT/ART estiver vazio e esta opcao estiver marcada, a RRT sera emitida primeiro. O numero capturado no boleto sera usado automaticamente nos documentos seguintes.", style="Muted.TLabel", wraplength=440).pack(anchor="w", pady=(10, 0))
        ttk.Label(docs_box, text="A assinatura escolhida sera aplicada visualmente nos documentos. A assinatura digital por certificado ainda deve ser conferida/aplicada fora, se exigida.", style="Muted.TLabel", wraplength=440).pack(anchor="w", pady=(10, 0))

        output_box = ttk.LabelFrame(content, text="6. Saida", style="Section.TLabelframe", padding=12)
        output_box.grid(row=4, column=1, sticky="nsew", padx=(8, 0), pady=(0, 12))
        output_box.columnconfigure(1, weight=1)
        ttk.Label(output_box, text="Pasta").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(output_box, textvariable=self.vars["output_dir"]).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(output_box, text="Escolher", command=self.choose_output).grid(row=0, column=2, padx=(8, 0), pady=4)
        ttk.Button(output_box, text="Gerar documentos", command=self.generate, style="Primary.TButton").grid(row=1, column=0, sticky="w", pady=(12, 0))
        ttk.Button(output_box, text="Abrir saida", command=self.open_output).grid(row=1, column=1, sticky="w", pady=(12, 0))
        ttk.Button(output_box, text="Abrir modelos", command=lambda: _open_path(app_antichamas_templates_dir())).grid(row=1, column=2, sticky="e", pady=(12, 0))
        ttk.Label(output_box, textvariable=self.status_var, style="Status.TLabel").grid(row=2, column=0, columnspan=3, sticky="w", pady=(10, 0))

        log_box = ttk.LabelFrame(content, text="Log", style="Section.TLabelframe", padding=10)
        log_box.grid(row=5, column=0, columnspan=2, sticky="nsew")
        self.log_text = scrolledtext.ScrolledText(log_box, height=11, wrap="word", font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)
        self._log("Pronto. Preencha os dados e clique em Gerar documentos.")

    def _entry(self, parent: ttk.Frame, row: int, col: int, label: str, key: str) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(parent, textvariable=self.vars[key]).grid(row=row, column=col + 1, sticky="ew", padx=(0, 14), pady=4)

    def _update_password_visibility(self) -> None:
        self.password_entry.configure(show="" if self.show_password_var.get() else "*")

    def choose_rrt_form(self) -> None:
        current = self.vars["formulario_rrt_path"].get().strip()
        initial = str(Path(current).parent) if current else str(Path.home())
        path = filedialog.askopenfilename(
            title="Escolher formulario RRT Word",
            filetypes=[("Formulario Word", "*.docx"), ("Todos os arquivos", "*.*")],
            initialdir=initial,
        )
        if not path:
            return
        self.vars["formulario_rrt_path"].set(path)
        self.load_rrt_form()

    def choose_signature(self) -> None:
        current = self.vars["assinatura_path"].get().strip()
        initial = str(Path(current).parent) if current else str(app_nr_signature_dir())
        path = filedialog.askopenfilename(
            title="Escolher imagem de assinatura",
            filetypes=[("Imagens", "*.jpg *.jpeg *.png"), ("Todos os arquivos", "*.*")],
            initialdir=initial,
        )
        if path:
            self.vars["assinatura_path"].set(path)
            self.status_var.set("Assinatura selecionada.")

    def choose_extemporaneous_proof(self) -> None:
        current = self.vars["rrt_comprovante_extemporaneo_path"].get().strip()
        initial = str(Path(current).parent) if current else str(Path.home())
        path = filedialog.askopenfilename(
            title="Escolher comprovante da RRT extemporanea",
            filetypes=[
                ("Documentos aceitos pelo SICCAU", "*.pdf *.doc *.txt *.jpg *.jpeg *.png *.gif *.dwg"),
                ("Todos os arquivos", "*.*"),
            ],
            initialdir=initial,
        )
        if path:
            self.vars["rrt_comprovante_extemporaneo_path"].set(path)
            self.status_var.set("Comprovante da RRT extemporanea selecionado.")

    def load_rrt_form(self) -> None:
        path = self.vars["formulario_rrt_path"].get().strip()
        if not path:
            messagebox.showwarning("DOC Assistente", "Escolha o formulario RRT Word primeiro.")
            return
        try:
            mapped = load_rrt_common_fields(path)
        except Exception as exc:
            messagebox.showerror("DOC Assistente", f"Nao consegui ler o formulario RRT:\n{exc}")
            return
        applied = []
        kept = []
        for key, value in mapped.items():
            if key not in self.vars:
                continue
            current = self.vars[key].get().strip()
            if key == "formulario_rrt_path":
                self.vars[key].set(value)
                continue
            if current:
                kept.append(key)
                continue
            self.vars[key].set(value)
            applied.append(key)
        self.status_var.set(f"Formulario RRT carregado: {Path(path).name}")
        if applied:
            self._log("Dados carregados do formulario RRT: " + ", ".join(applied))
        if kept:
            self._log("Mantive campos ja preenchidos manualmente: " + ", ".join(kept))
        self.activity_values = default_antichamas_activity_values(self.vars["area_cobertura"].get().strip())
        self.activity_status_var.set("Atividades padrao recarregadas: 2.1.3 e 2.5.5.")

    def choose_output(self) -> None:
        path = filedialog.askdirectory(title="Escolher pasta de saida", initialdir=self.vars["output_dir"].get())
        if path:
            self.vars["output_dir"].set(path)

    def open_output(self) -> None:
        path = Path(self.vars["output_dir"].get() or app_antichamas_output_dir())
        path.mkdir(parents=True, exist_ok=True)
        _open_path(path)

    def _refresh_activity_defaults(self) -> None:
        current = default_antichamas_activity_values(self.vars["area_cobertura"].get().strip())
        if not self.activity_values:
            self.activity_values = current
            return
        for key, value in current.items():
            if key not in self.activity_values or (key.endswith("_quantidade") and not self.activity_values.get(key)):
                self.activity_values[key] = value

    def open_activity_editor(self) -> bool:
        self._refresh_activity_defaults()
        dialog = tk.Toplevel(self.root)
        dialog.title("Vincular atividades RRT Anti-chamas")
        dialog.geometry("1040x700")
        dialog.minsize(900, 560)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        dialog.rowconfigure(1, weight=1)

        header = ttk.Frame(dialog, padding=12)
        header.grid(row=0, column=0, sticky="ew")
        ttk.Label(
            header,
            text="Revise as atividades antes de emitir a RRT Anti-chamas.",
            font=("Segoe UI", 11, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            header,
            text="Esta tela usa o mesmo catalogo do RRT normal. Padrao inicial: 2.1.3 e 2.5.5 marcadas com a area de cobertura.",
        ).pack(anchor="w", pady=(4, 0))

        body = ttk.Frame(dialog, padding=(12, 0, 12, 8))
        body.grid(row=1, column=0, sticky="nsew")
        body.columnconfigure(0, weight=1)
        body.rowconfigure(0, weight=1)
        notebook = ttk.Notebook(body)
        notebook.grid(row=0, column=0, sticky="nsew")

        catalog = load_activity_catalog()
        unit_options = list(catalog.get("units", DEFAULT_UNITS) or DEFAULT_UNITS)
        for unit in ["m²", "UN", "kg", "kVA"]:
            if unit not in unit_options:
                unit_options.append(unit)

        row_vars: dict[str, tuple[tk.BooleanVar, tk.StringVar, tk.StringVar]] = {}

        def add_section(prefix: str, title: str) -> None:
            outer = ttk.Frame(notebook, padding=8)
            notebook.add(outer, text=title)
            outer.columnconfigure(0, weight=1)
            outer.rowconfigure(0, weight=1)
            canvas = tk.Canvas(outer, highlightthickness=0)
            scroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
            frame = ttk.Frame(canvas)
            window_id = canvas.create_window((0, 0), window=frame, anchor="nw")
            canvas.configure(yscrollcommand=scroll.set)
            canvas.grid(row=0, column=0, sticky="nsew")
            scroll.grid(row=0, column=1, sticky="ns")
            frame.bind("<Configure>", lambda _event: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.bind("<Configure>", lambda event: canvas.itemconfigure(window_id, width=event.width))
            frame.columnconfigure(1, weight=1)
            ttk.Label(frame, text="", width=3).grid(row=0, column=0, sticky="w", pady=(0, 6))
            ttk.Label(frame, text="Atividade", font=("Segoe UI", 9, "bold")).grid(row=0, column=1, sticky="w", padx=(0, 8), pady=(0, 6))
            ttk.Label(frame, text="Quantidade", font=("Segoe UI", 9, "bold")).grid(row=0, column=2, sticky="w", padx=8, pady=(0, 6))
            ttk.Label(frame, text="Unidade", font=("Segoe UI", 9, "bold")).grid(row=0, column=3, sticky="w", padx=8, pady=(0, 6))
            for row_index, entry in enumerate(activity_slots(entries_for_prefix(prefix)), start=1):
                code = str(entry.get("code", "") or "")
                occurrence = int(entry.get("occurrence", 1) or 1)
                max_occurrences = int(entry.get("max_occurrences", 1) or 1)
                key = code_to_key(prefix, code, occurrence)
                occurrence_label = "" if max_occurrences <= 1 else f" | ocorrencia {occurrence} de {max_occurrences}"
                label = f"{code} - {entry.get('label', '')}{occurrence_label}"
                checked = tk.BooleanVar(value=str(self.activity_values.get(key, "")).strip().lower() == "sim")
                quantity = tk.StringVar(value=self.activity_values.get(f"{key}_quantidade", ""))
                unit = tk.StringVar(value=self.activity_values.get(f"{key}_unidade", "") or str(entry.get("default_unit", "") or "m²"))
                row_vars[key] = (checked, quantity, unit)
                ttk.Checkbutton(frame, variable=checked).grid(row=row_index, column=0, sticky="n", padx=(0, 6), pady=3)
                ttk.Label(frame, text=label, wraplength=610).grid(row=row_index, column=1, sticky="ew", pady=3)
                ttk.Entry(frame, textvariable=quantity, width=14).grid(row=row_index, column=2, sticky="ew", padx=(8, 4), pady=3)
                ttk.Combobox(frame, textvariable=unit, values=unit_options, width=10).grid(row=row_index, column=3, sticky="ew", pady=3)

        add_section("projeto", "Projeto")
        add_section("execucao", "Execução")

        footer = ttk.Frame(dialog, padding=12)
        footer.grid(row=2, column=0, sticky="ew")
        footer.columnconfigure(0, weight=1)
        saved = {"value": False}

        def save() -> None:
            selected_count = 0
            new_values = default_antichamas_activity_values(self.vars["area_cobertura"].get().strip())
            for key, (checked, quantity, unit) in row_vars.items():
                is_selected = bool(checked.get())
                new_values[key] = "sim" if is_selected else "nao"
                new_values[f"{key}_quantidade"] = quantity.get().strip() if is_selected else ""
                new_values[f"{key}_unidade"] = unit.get().strip() if is_selected else ""
                if not is_selected:
                    continue
                selected_count += 1
                if not new_values[f"{key}_quantidade"] or not new_values[f"{key}_unidade"]:
                    messagebox.showwarning(
                        "DOC Assistente",
                        "Toda atividade marcada precisa de quantidade e unidade.",
                        parent=dialog,
                    )
                    return
            if selected_count == 0:
                messagebox.showwarning("DOC Assistente", "Marque ao menos uma atividade para emitir a RRT.", parent=dialog)
                return
            new_values["projeto"] = "sim" if any(new_values.get(k, "") == "sim" for k in new_values if k.startswith("projeto_") and not k.endswith(("_quantidade", "_unidade"))) else "nao"
            new_values["execucao"] = "sim" if any(new_values.get(k, "") == "sim" for k in new_values if k.startswith("execucao_") and not k.endswith(("_quantidade", "_unidade"))) else "nao"
            self.activity_values = new_values
            self.activity_status_var.set(f"Atividades confirmadas: {selected_count} marcada(s).")
            saved["value"] = True
            dialog.destroy()

        ttk.Button(footer, text="Cancelar", command=dialog.destroy).grid(row=0, column=1, padx=(8, 0), sticky="e")
        ttk.Button(footer, text="Salvar atividades", command=save, style="Primary.TButton").grid(row=0, column=2, padx=(8, 0), sticky="e")
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        self.root.wait_window(dialog)
        return bool(saved["value"])

    def _selected_docs(self) -> list[str]:
        return [key for key, var in self.doc_vars.items() if var.get()]

    def _values(self) -> dict[str, object]:
        private_keys = {"output_dir", "cau_login", "cau_password", "rrt_timeout"}
        values = {key: var.get().strip() for key, var in self.vars.items() if key not in private_keys}
        values["tratamento_ignifugacao"] = bool(self.tratamento_var.get())
        return values

    def generate(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        selected = self._selected_docs()
        if not selected:
            messagebox.showwarning("DOC Assistente", "Selecione ao menos um documento.")
            return
        values = self._values()
        output_dir = self.vars["output_dir"].get().strip() or str(app_antichamas_output_dir())
        emit_rrt = "rrt_antichamas" in selected
        cau_login = self.vars["cau_login"].get().strip()
        cau_password = self.vars["cau_password"].get()
        try:
            rrt_timeout = max(1, int(self.vars["rrt_timeout"].get().strip() or "20"))
        except ValueError:
            messagebox.showwarning("DOC Assistente", "Timeout da RRT deve ser um numero em minutos.")
            return
        if emit_rrt:
            if not cau_login or not cau_password:
                messagebox.showwarning("DOC Assistente", "Informe login e senha do SICCAU para emitir a RRT Anti-chamas.")
                return
            proof_raw = str(values.get("rrt_comprovante_extemporaneo_path", "") or "").strip()
            if proof_raw:
                proof = Path(proof_raw)
                allowed = {".doc", ".pdf", ".txt", ".jpg", ".jpeg", ".png", ".gif", ".dwg"}
                if not proof.is_file():
                    messagebox.showwarning("DOC Assistente", "O comprovante da RRT extemporanea nao foi encontrado.")
                    return
                if proof.suffix.lower() not in allowed:
                    messagebox.showwarning("DOC Assistente", "Formato invalido para o comprovante da RRT extemporanea.")
                    return
                if proof.stat().st_size > 2 * 1024 * 1024:
                    messagebox.showwarning("DOC Assistente", "O comprovante excede o limite de 2 MB do SICCAU.")
                    return
            try:
                form_values = read_word_form(Path(str(values.get("formulario_rrt_path", "") or "")))
                start_raw = str(form_values.get("data_inicio", "") or "").strip()
                start_date = datetime.strptime(start_raw, "%d/%m/%Y").date()
            except Exception:
                start_date = None
            if start_date and start_date < datetime.now().date() and not proof_raw:
                messagebox.showwarning(
                    "DOC Assistente",
                    "A data de inicio ja passou e o SICCAU tratara esta RRT como extemporanea. "
                    "Escolha um documento comprobatorio de ate 2 MB antes de emitir.",
                )
                return
            if not self.open_activity_editor():
                self.status_var.set("Emissao da RRT cancelada: atividades nao confirmadas.")
                return
            values["activity_overrides"] = dict(self.activity_values)
            evento = str(values.get("evento", "") or Path(str(values.get("formulario_rrt_path", ""))).stem or "este formulario")
            if not messagebox.askyesno(
                "DOC Assistente",
                "A opcao Emitir RRT Anti-chamas criara uma RRT real no SICCAU e tentara gerar boleto.\n\n"
                f"Evento/formulario: {evento}\n\nContinuar?",
            ):
                return
        self.status_var.set("Emitindo RRT e/ou gerando documentos anti-chamas..." if emit_rrt else "Gerando documentos anti-chamas...")
        self._log("Emitindo RRT Anti-chamas..." if emit_rrt else "Gerando documentos...")

        def worker() -> None:
            try:
                result = generate_antichamas_documents(
                    values,
                    output_dir,
                    selected=selected,
                    cau_login=cau_login,
                    cau_password=cau_password,
                    rrt_visivel=bool(self.rrt_visivel_var.get()),
                    rrt_timeout=rrt_timeout,
                )
                self._queue.put(("done", result))
            except Exception as exc:
                self._queue.put(("error", exc))

        self._thread = threading.Thread(target=worker, daemon=True)
        self._thread.start()

    def _drain_queue(self) -> None:
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "done":
                    self._generation_done(payload)
                elif kind == "error":
                    self._generation_error(payload)
        except queue.Empty:
            pass
        self.root.after(150, self._drain_queue)

    def _generation_done(self, result: object) -> None:
        if not isinstance(result, dict):
            return
        docs = result.get("documents", [])
        count = len(docs) if isinstance(docs, list) else 0
        output_dir = Path(str(result.get("output_dir", "")))
        data = result.get("data", {})
        if isinstance(data, dict):
            numero_rrt = str(data.get("rrt", "") or "").strip()
            if numero_rrt:
                self.vars["rrt"].set(numero_rrt)
        self.summary_var.set(f"{count} documento(s) gerado(s)")
        self.status_var.set(f"Concluido: {output_dir}")
        self._log(f"Concluido: {output_dir}")
        emission = result.get("rrt_emission", {})
        if isinstance(emission, dict) and emission.get("numero_rrt_capturado"):
            self._log(f"RRT capturada: {emission.get('numero_rrt_capturado')}")
        if isinstance(docs, list):
            for item in docs:
                if not isinstance(item, dict):
                    continue
                self._log(f"- {item.get('kind', '')}")
                if item.get("docx_path"):
                    self._log(f"  DOCX: {item.get('docx_path')}")
                if item.get("pdf_path"):
                    self._log(f"  PDF: {item.get('pdf_path')}")
                if item.get("warning"):
                    self._log(f"  AVISO: {item.get('warning')}")
        messagebox.showinfo("DOC Assistente", f"Documentos gerados em:\n{output_dir}")

    def _generation_error(self, error: object) -> None:
        message = str(error)
        self.status_var.set("Falha ao gerar documentos.")
        self._log(f"ERRO: {message}")
        if isinstance(error, AntiChamasError):
            messagebox.showerror("DOC Assistente", message)
        else:
            messagebox.showerror("DOC Assistente", f"Falha inesperada:\n{message}")

    def _log(self, text: str) -> None:
        self.log_text.insert("end", str(text).rstrip() + "\n")
        self.log_text.see("end")


def main() -> int:
    root = tk.Tk()
    AntiChamasGui(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
