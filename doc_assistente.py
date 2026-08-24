# -*- coding: utf-8 -*-
"""Single launcher for DOC Assistente: RRT + NR + Anti-chamas."""
from __future__ import annotations

import argparse
import math
import os
import subprocess
import sys
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, ttk

from app_runtime import app_base_dir, app_system_dir


NAVY = "#123a5a"
NAVY_DARK = "#0d2c45"
ORANGE = "#f28c28"
BG = "#f4f7fb"
PANEL = "#ffffff"
TEXT = "#203040"
MUTED = "#607080"


def _launch_args(mode: str) -> list[str]:
    if getattr(sys, "frozen", False):
        return [sys.executable, mode]
    return [sys.executable, str(Path(__file__).resolve()), mode]


def _launch(mode: str) -> None:
    try:
        subprocess.Popen(_launch_args(mode), cwd=str(app_base_dir()))
    except Exception as exc:
        messagebox.showerror("DOC Assistente", f"Nao consegui abrir o modulo:\n{exc}")


def _open_base_dir() -> None:
    try:
        os.startfile(str(app_base_dir()))
    except Exception as exc:
        messagebox.showerror("DOC Assistente", f"Nao consegui abrir a pasta:\n{exc}")


def _logo_path() -> Path | None:
    candidates = [
        app_system_dir() / "assets" / "logo_doc.png",
        Path(__file__).resolve().parent / "assets" / "logo_doc.png",
    ]
    for path in candidates:
        if path.is_file():
            return path
    return None


class MainMenu:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("DOC Assistente")
        self.root.geometry("1040x580")
        self.root.minsize(900, 520)
        self.logo_image: tk.PhotoImage | None = None
        self._build_ui()

    def _build_ui(self) -> None:
        self.root.configure(bg=BG)
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Main.TFrame", background=BG)
        style.configure("Header.TLabel", background=NAVY, foreground="white", font=("Segoe UI", 24, "bold"))
        style.configure("HeaderSub.TLabel", background=NAVY, foreground="#dfeaf3", font=("Segoe UI", 10))
        style.configure("Footer.TButton", font=("Segoe UI", 9))

        header = tk.Frame(self.root, bg=NAVY, height=135)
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
                factor = max(1, math.ceil(max(image.width() / 140, image.height() / 82)))
                self.logo_image = image.subsample(factor, factor)
                tk.Label(header, image=self.logo_image, bg=NAVY).pack(side="left", padx=(26, 18))
            except tk.TclError:
                self.logo_image = None

        title_area = tk.Frame(header, bg=NAVY)
        title_area.pack(side="left", fill="both", expand=True, padx=(0, 24), pady=24)
        ttk.Label(title_area, text="DOC Assistente", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            title_area,
            text="Menu unico para automacao RRT, NR e documentacao anti-chamas.",
            style="HeaderSub.TLabel",
        ).pack(anchor="w", pady=(6, 0))

        main = ttk.Frame(self.root, style="Main.TFrame", padding=22)
        main.pack(fill="both", expand=True)
        main.columnconfigure(0, weight=1)
        main.columnconfigure(1, weight=1)
        main.columnconfigure(2, weight=1)
        main.rowconfigure(0, weight=1)

        self._module_panel(
            main,
            column=0,
            title="Automacao RRT",
            subtitle="Emissao, retificacao, RRT definitiva, boletos, fichas TXT e descritivo tecnico.",
            button_text="Abrir Automacao RRT",
            command=lambda: _launch("--rrt"),
            accent=NAVY,
        )
        self._module_panel(
            main,
            column=1,
            title="Automacao NR",
            subtitle="Certificados por Excel, templates PDF, assinatura, ZIP central e copia do lote.",
            button_text="Abrir Automacao NR",
            command=lambda: _launch("--nr"),
            accent=ORANGE,
        )
        self._module_panel(
            main,
            column=2,
            title="Anti-chamas",
            subtitle="Anexo Q/CMAR, atestados e certificado antichamas prontos para assinatura digital.",
            button_text="Abrir Anti-chamas",
            command=lambda: _launch("--antichamas"),
            accent="#2f8f83",
        )

        footer = ttk.Frame(self.root, style="Main.TFrame", padding=(22, 0, 22, 18))
        footer.pack(fill="x")
        ttk.Button(footer, text="Abrir pasta do programa", command=_open_base_dir, style="Footer.TButton").pack(side="left")
        ttk.Button(footer, text="Sair", command=self.root.destroy, style="Footer.TButton").pack(side="right")

    def _module_panel(
        self,
        parent: ttk.Frame,
        *,
        column: int,
        title: str,
        subtitle: str,
        button_text: str,
        command,
        accent: str,
    ) -> None:
        outer = tk.Frame(parent, bg=PANEL, highlightbackground="#d8e1ea", highlightthickness=1)
        if column == 0:
            padx = (0, 8)
        elif column == 1:
            padx = (8, 8)
        else:
            padx = (8, 0)
        outer.grid(row=0, column=column, sticky="nsew", padx=padx)
        outer.columnconfigure(0, weight=1)
        tk.Frame(outer, bg=accent, height=6).pack(fill="x")
        body = tk.Frame(outer, bg=PANEL, padx=20, pady=20)
        body.pack(fill="both", expand=True)
        tk.Label(body, text=title, bg=PANEL, fg=NAVY, font=("Segoe UI", 16, "bold")).pack(anchor="w")
        tk.Label(
            body,
            text=subtitle,
            bg=PANEL,
            fg=MUTED,
            font=("Segoe UI", 10),
            justify="left",
            wraplength=300,
        ).pack(anchor="w", pady=(8, 18))
        button = tk.Button(
            body,
            text=button_text,
            command=command,
            bg=accent,
            fg="white",
            activebackground=NAVY_DARK if accent == NAVY else "#d87310",
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 11, "bold"),
            padx=14,
            pady=10,
            cursor="hand2",
        )
        button.pack(anchor="w", pady=(4, 0))


def run_menu() -> int:
    root = tk.Tk()
    MainMenu(root)
    root.mainloop()
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="DOC Assistente")
    parser.add_argument("--rrt", action="store_true", help="abrir Automacao RRT")
    parser.add_argument("--nr", action="store_true", help="abrir Automacao NR")
    parser.add_argument("--antichamas", action="store_true", help="abrir documentacao Anti-chamas")
    args = parser.parse_args(argv)

    if args.rrt:
        from interface_rrt import main as rrt_main

        return rrt_main()
    if args.nr:
        from nr_interface import main as nr_main

        return nr_main()
    if args.antichamas:
        from antichamas_interface import main as antichamas_main

        return antichamas_main()
    return run_menu()


if __name__ == "__main__":
    raise SystemExit(main())
