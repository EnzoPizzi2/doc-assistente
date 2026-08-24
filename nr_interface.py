# -*- coding: utf-8 -*-
"""Tkinter interface for Automacao NR inside DOC Assistente."""
from __future__ import annotations

import math
import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from app_runtime import (
    app_nr_output_dir,
    app_nr_signature_dir,
    app_nr_spreadsheets_dir,
    app_nr_templates_dir,
    app_system_dir,
)
from nr_certificados import gerar_certificados, nome_oficial_nr, validar_planilha


NAVY = "#123a5a"
NAVY_DARK = "#0d2c45"
ORANGE = "#f28c28"
BG = "#f4f7fb"
PANEL = "#ffffff"
TEXT = "#203040"
MUTED = "#607080"


def _default_excel() -> Path:
    return app_nr_spreadsheets_dir() / "ARQUIVO_EXCEL.xlsx"


def _default_signature() -> Path:
    return app_nr_signature_dir() / "assinatura.jpg"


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
    path = Path(path)
    if path.exists():
        os.startfile(str(path))


class NRAutomationGui:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DOC Assistente - Automacao NR")
        self.root.geometry("1180x760")
        self.root.minsize(980, 680)

        self.excel_var = tk.StringVar(value=str(_default_excel()))
        self.templates_var = tk.StringVar(value=str(app_nr_templates_dir()))
        self.signature_var = tk.StringVar(value=str(_default_signature()))
        self.output_var = tk.StringVar(value=str(app_nr_output_dir()))
        self.pdf_copy_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(value="Escolha os arquivos e valide a planilha.")
        self.summary_var = tk.StringVar(value="0 alunos | 0 gerados | 0 erros")

        self.logo_image: tk.PhotoImage | None = None
        self._queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._generation_thread: threading.Thread | None = None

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
        style.configure("Accent.TLabel", background=BG, foreground=ORANGE, font=("Segoe UI", 10, "bold"))
        style.configure("Muted.TLabel", background=BG, foreground=MUTED)
        style.configure("Status.TLabel", background=BG, foreground=TEXT, font=("Segoe UI", 10, "bold"))

        header = tk.Frame(self.root, bg=NAVY, height=110)
        header.pack(fill="x")
        header.pack_propagate(False)

        logo_file = _logo_path()
        if logo_file:
            try:
                image = tk.PhotoImage(file=str(logo_file))
                try:
                    self.root.iconphoto(False, image)
                except tk.TclError:
                    pass
                factor = max(1, math.ceil(max(image.width() / 120, image.height() / 70)))
                self.logo_image = image.subsample(factor, factor)
                tk.Label(header, image=self.logo_image, bg=NAVY).pack(side="left", padx=(22, 14))
            except tk.TclError:
                self.logo_image = None

        title_area = tk.Frame(header, bg=NAVY)
        title_area.pack(side="left", fill="both", expand=True, padx=(0, 18), pady=18)
        ttk.Label(title_area, text="Automacao NR", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            title_area,
            text="Certificados por Excel, templates PDF, assinatura e copia organizada do lote.",
            style="HeaderSub.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        badge = tk.Label(
            header,
            textvariable=self.summary_var,
            bg=NAVY_DARK,
            fg="white",
            font=("Segoe UI", 10, "bold"),
            padx=14,
            pady=8,
        )
        badge.pack(side="right", padx=22)

        main = ttk.Frame(self.root, style="Main.TFrame", padding=18)
        main.pack(fill="both", expand=True)

        paths = ttk.LabelFrame(main, text="1. Arquivos e pastas", style="Section.TLabelframe", padding=12)
        paths.pack(fill="x", pady=(0, 12))
        self._path_row(paths, 0, "Planilha Excel", self.excel_var, self._choose_excel)
        self._path_row(paths, 1, "Templates PDF", self.templates_var, self._choose_templates)
        self._path_row(paths, 2, "Assinatura", self.signature_var, self._choose_signature)
        self._path_row(paths, 3, "Saida central", self.output_var, self._choose_output)
        self._path_row(paths, 4, "Pasta do lote (somente PDFs)", self.pdf_copy_var, self._choose_pdf_copy)
        paths.columnconfigure(1, weight=1)

        hint = ttk.Label(
            paths,
            text="Os arquivos podem vir de qualquer pasta. A saida central guarda PDFs, ZIP e resumo; a pasta do lote recebe somente PDFs.",
            style="Muted.TLabel",
        )
        hint.grid(row=5, column=0, columnspan=3, sticky="w", pady=(6, 0))

        actions = ttk.Frame(main, style="Main.TFrame")
        actions.pack(fill="x", pady=(0, 10))
        self.validate_btn = ttk.Button(actions, text="2. Validar planilha", command=self.validate_sheet)
        self.validate_btn.pack(side="left")
        self.generate_btn = ttk.Button(
            actions,
            text="3. Gerar certificados",
            style="Primary.TButton",
            command=self.generate_certificates,
        )
        self.generate_btn.pack(side="left", padx=8)
        ttk.Button(actions, text="Abrir saida central", command=self.open_output).pack(side="left")
        ttk.Button(actions, text="Abrir lote PDFs", command=self.open_pdf_copy).pack(side="left", padx=(8, 0))
        ttk.Label(actions, textvariable=self.status_var, style="Status.TLabel").pack(side="left", padx=16)

        center = ttk.Frame(main, style="Main.TFrame")
        center.pack(fill="both", expand=True)
        center.columnconfigure(0, weight=3)
        center.columnconfigure(1, weight=2)
        center.rowconfigure(0, weight=1)

        preview = ttk.LabelFrame(center, text="Previa da planilha", style="Section.TLabelframe", padding=8)
        preview.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        self._build_preview(preview)

        logs = ttk.LabelFrame(center, text="Log e resumo", style="Section.TLabelframe", padding=8)
        logs.grid(row=0, column=1, sticky="nsew")
        self.log_text = scrolledtext.ScrolledText(logs, height=12, wrap="word", font=("Consolas", 9))
        self.log_text.pack(fill="both", expand=True)
        self._log("Pronto. Valide a planilha antes de gerar.")

    def _build_preview(self, parent: ttk.Frame) -> None:
        columns = ("linha", "nome", "cpf", "curso", "inicio", "termino", "status")
        self.tree = ttk.Treeview(parent, columns=columns, show="headings", height=14)
        headings = {
            "linha": "Linha",
            "nome": "Nome",
            "cpf": "CPF",
            "curso": "Curso",
            "inicio": "Inicio",
            "termino": "Termino",
            "status": "Status",
        }
        widths = {
            "linha": 55,
            "nome": 220,
            "cpf": 125,
            "curso": 230,
            "inicio": 78,
            "termino": 78,
            "status": 160,
        }
        for column in columns:
            self.tree.heading(column, text=headings[column])
            self.tree.column(column, width=widths[column], stretch=column in {"nome", "curso", "status"})
        yscroll = ttk.Scrollbar(parent, orient="vertical", command=self.tree.yview)
        xscroll = ttk.Scrollbar(parent, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(0, weight=1)

    def _path_row(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: tk.StringVar,
        command,
    ) -> None:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=(0, 8), pady=4)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row, column=1, sticky="ew", pady=4)
        ttk.Button(parent, text="Escolher", command=command).grid(row=row, column=2, padx=(8, 0), pady=4)

    def _choose_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Escolher planilha Excel",
            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path(self.excel_var.get()).parent),
        )
        if path:
            self.excel_var.set(path)
            self.status_var.set("Planilha alterada. Valide novamente.")

    def _choose_templates(self) -> None:
        path = filedialog.askdirectory(
            title="Escolher pasta de templates",
            initialdir=str(Path(self.templates_var.get())),
        )
        if path:
            self.templates_var.set(path)
            self.status_var.set("Pasta de templates alterada. Valide novamente.")

    def _choose_signature(self) -> None:
        path = filedialog.askopenfilename(
            title="Escolher imagem de assinatura",
            filetypes=[("Imagens", "*.jpg *.jpeg *.png"), ("Todos os arquivos", "*.*")],
            initialdir=str(Path(self.signature_var.get()).parent),
        )
        if path:
            self.signature_var.set(path)
            self.status_var.set("Assinatura alterada. Valide novamente.")

    def _choose_output(self) -> None:
        path = filedialog.askdirectory(
            title="Escolher pasta de saida central",
            initialdir=str(Path(self.output_var.get())),
        )
        if path:
            self.output_var.set(path)

    def _choose_pdf_copy(self) -> None:
        initial = Path(self.pdf_copy_var.get() or self.output_var.get()).parent
        path = filedialog.askdirectory(
            title="Escolher pasta do lote NR (somente PDFs)",
            initialdir=str(initial),
        )
        if path:
            self.pdf_copy_var.set(path)

    def _log(self, text: str) -> None:
        self.log_text.insert("end", text.rstrip() + "\n")
        self.log_text.see("end")

    def _clear_tree(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)

    def validate_sheet(self) -> None:
        self._clear_tree()
        excel = Path(self.excel_var.get())
        templates = Path(self.templates_var.get())
        signature = Path(self.signature_var.get()) if self.signature_var.get().strip() else None
        result = validar_planilha(excel, templates, signature)

        for student in result.students:
            status = "OK"
            try:
                course_name = nome_oficial_nr(student.curso)
            except Exception as exc:
                course_name = student.curso
                status = str(exc)
            missing = [
                label
                for label, value in [
                    ("nome", student.nome),
                    ("cpf", student.cpf),
                    ("curso", student.curso),
                    ("inicio", student.inicio),
                    ("termino", student.termino),
                ]
                if not value
            ]
            if missing:
                status = "Campos vazios: " + ", ".join(missing)
            self.tree.insert(
                "",
                "end",
                values=(
                    student.row_number,
                    student.nome,
                    student.cpf,
                    course_name,
                    student.inicio,
                    student.termino,
                    status,
                ),
            )

        for warning in result.warnings:
            self._log("AVISO: " + warning)
        for error in result.errors:
            self._log("ERRO: " + error)
        for missing_template in result.missing_templates:
            self._log("ERRO: " + missing_template)

        if result.valid:
            self.status_var.set(f"Planilha valida: {len(result.students)} aluno(s).")
            self.summary_var.set(f"{len(result.students)} alunos | 0 gerados | 0 erros")
            self._log(f"Validacao OK: {len(result.students)} aluno(s).")
        else:
            count = len(result.errors) + len(result.missing_templates)
            self.status_var.set(f"Validacao com {count} problema(s).")
            self.summary_var.set(f"{len(result.students)} alunos | validacao incompleta")
            self._log("Validacao incompleta. Corrija os problemas antes de gerar.")

    def _ensure_pdf_copy_dir(self, output: Path) -> Path | None:
        raw = self.pdf_copy_var.get().strip()
        if not raw:
            chosen = filedialog.askdirectory(
                title="Escolha onde salvar o lote NR (somente PDFs)",
                initialdir=str(output.parent),
            )
            if not chosen:
                self.status_var.set("Geracao cancelada: pasta do lote nao escolhida.")
                return None
            self.pdf_copy_var.set(chosen)
            raw = chosen
        pdf_copy = Path(raw)
        try:
            if pdf_copy.resolve() == output.resolve():
                messagebox.showwarning(
                    "Automacao NR",
                    "Escolha uma pasta de lote diferente da saida central. A saida central ja guarda PDFs, ZIP e resumo.",
                )
                return None
        except OSError:
            pass
        return pdf_copy

    def generate_certificates(self) -> None:
        if self._generation_thread and self._generation_thread.is_alive():
            return
        output = Path(self.output_var.get())
        output.mkdir(parents=True, exist_ok=True)
        pdf_copy = self._ensure_pdf_copy_dir(output)
        if pdf_copy is None:
            return

        self._set_busy(True)
        self.status_var.set("Gerando certificados...")
        self._log("Iniciando geracao.")
        self._log(f"Saida central: {output}")
        self._log(f"Pasta do lote PDF: {pdf_copy}")

        def worker() -> None:
            try:
                result = gerar_certificados(
                    excel_path=Path(self.excel_var.get()),
                    templates_dir=Path(self.templates_var.get()),
                    signature_path=Path(self.signature_var.get()) if self.signature_var.get().strip() else None,
                    output_dir=output,
                    pdf_copy_dir=pdf_copy,
                    progress_cb=lambda msg: self._queue.put(("log", msg)),
                )
                self._queue.put(("done", result))
            except Exception as exc:
                self._queue.put(("error", str(exc)))

        self._generation_thread = threading.Thread(target=worker, daemon=True)
        self._generation_thread.start()

    def _set_busy(self, busy: bool) -> None:
        state = "disabled" if busy else "normal"
        self.validate_btn.configure(state=state)
        self.generate_btn.configure(state=state)

    def _drain_queue(self) -> None:
        try:
            while True:
                kind, payload = self._queue.get_nowait()
                if kind == "log":
                    self._log(str(payload))
                elif kind == "error":
                    self._set_busy(False)
                    self.status_var.set("Erro na geracao.")
                    self._log("ERRO: " + str(payload))
                    messagebox.showerror("Automacao NR", str(payload))
                elif kind == "done":
                    self._set_busy(False)
                    result = payload
                    self.status_var.set(
                        f"Gerados {result.generated_count}; copiados {result.copied_count}; erros {result.error_count}."
                    )
                    self.summary_var.set(
                        f"{len(result.results)} alunos | {result.generated_count} gerados | {result.error_count} erros"
                    )
                    self._log(
                        f"Gerados: {result.generated_count}. Copias PDF: {result.copied_count}. Erros: {result.error_count}."
                    )
                    if result.zip_path:
                        self._log(f"ZIP final: {result.zip_path}")
                    if result.pdf_copy_dir:
                        self._log(f"Pasta do lote PDF: {result.pdf_copy_dir}")
                    self._log(f"Resumo: {result.summary_json}")
                    for warning in result.warnings:
                        self._log("AVISO: " + warning)
                    for item in result.results:
                        if item.status == "erro":
                            self._log(f"ERRO linha {item.row_number} - {item.nome}: {item.error}")
                    messagebox.showinfo(
                        "Automacao NR",
                        f"Certificados gerados: {result.generated_count}\n"
                        f"PDFs copiados para o lote: {result.copied_count}\n"
                        f"Erros: {result.error_count}\n"
                        f"ZIP central: {result.zip_path or 'nao gerado'}",
                    )
        except queue.Empty:
            pass
        self.root.after(150, self._drain_queue)

    def open_output(self) -> None:
        output = Path(self.output_var.get())
        output.mkdir(parents=True, exist_ok=True)
        _open_path(output)

    def open_pdf_copy(self) -> None:
        path_text = self.pdf_copy_var.get().strip()
        if not path_text:
            self._choose_pdf_copy()
            path_text = self.pdf_copy_var.get().strip()
        if path_text:
            path = Path(path_text)
            path.mkdir(parents=True, exist_ok=True)
            _open_path(path)


def main() -> int:
    root = tk.Tk()
    NRAutomationGui(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
