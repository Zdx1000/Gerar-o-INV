from __future__ import annotations

import contextlib
import os
import queue
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
import tkinter as tk
from tkinter import messagebox, ttk

def get_app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


BASE_DIR = get_app_base_dir()
os.chdir(BASE_DIR)

from components.config import DIRETORIO, NOMES_PLANILHAS
from servidor import chamar_funcao


APP_TITLE = "Gerador INV"
OUTPUT_DIR = BASE_DIR / "Sincronismo"
DATA_DIR = BASE_DIR / DIRETORIO
CONFIG_DIR = BASE_DIR / "Config"

REQUIRED_FILES = (
    ("Restante de contagem", DATA_DIR, "Descri"),
    ("Inventário de endereços", DATA_DIR, "Invent"),
    ("Fila de trabalho", DATA_DIR, "Fila_"),
    ("Endereços de separação", DATA_DIR, "Endere"),
    ("Configuração", CONFIG_DIR, "Config"),
)

COLORS = {
    "bg": "#0b1110",
    "panel": "#111817",
    "panel_alt": "#161f1e",
    "line": "#25302f",
    "text": "#eef5f3",
    "muted": "#8f9c98",
    "accent": "#18e0c1",
    "accent_dark": "#0fb79d",
    "blue": "#17b9e6",
    "success": "#29d17d",
    "warning": "#f0b447",
    "error": "#ef6262",
}


class QueueWriter:
    def __init__(self, message_queue: queue.Queue[tuple[str, object]]) -> None:
        self.message_queue = message_queue

    def write(self, text: str) -> None:
        if text:
            self.message_queue.put(("log", text))

    def flush(self) -> None:
        pass


class GeradorInvApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()

        self.title(APP_TITLE)
        self.geometry("820x560")
        self.minsize(940, 800)
        self.configure(bg=COLORS["bg"])
        self.resizable(False, False)

        self.message_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self.worker: threading.Thread | None = None
        self.last_output_path: Path | None = self.find_latest_output()

        self.status_text = tk.StringVar(value="Pronto")
        self.status_color = COLORS["success"]
        self.metric_vars = {
            "dados": tk.StringVar(),
            "config": tk.StringVar(),
            "saida": tk.StringVar(),
            "abas": tk.StringVar(value=str(len(NOMES_PLANILHAS))),
        }
        self.last_file_var = tk.StringVar(value=self.format_last_file())
        self.file_status_vars: list[tuple[tk.StringVar, tk.StringVar]] = []

        self.configure_styles()
        self.build_ui()
        self.refresh_file_status()
        self.after(120, self.process_queue)

    def configure_styles(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Inv.Horizontal.TProgressbar",
            troughcolor=COLORS["panel_alt"],
            background=COLORS["accent"],
            bordercolor=COLORS["panel_alt"],
            lightcolor=COLORS["accent"],
            darkcolor=COLORS["accent"],
        )

    def build_ui(self) -> None:
        root = tk.Frame(self, bg=COLORS["bg"])
        root.pack(fill="both", expand=True, padx=16, pady=14)
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(3, weight=1)

        self.build_header(root)
        self.build_metrics(root)
        self.build_actions(root)
        self.build_body(root)

    def build_header(self, parent: tk.Frame) -> None:
        header = tk.Frame(parent, bg=COLORS["bg"])
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        title_block = tk.Frame(header, bg=COLORS["bg"])
        title_block.grid(row=0, column=0, sticky="w")

        tk.Label(
            title_block,
            text="Gerador de contagens do Inventário cíclico",
            bg=COLORS["bg"],
            fg=COLORS["accent"],
            font=("Segoe UI", 23, "bold"),
        ).pack(anchor="w")
        tk.Label(
            title_block,
            text="Processamento de planilhas para sincronismo",
            bg=COLORS["bg"],
            fg=COLORS["muted"],
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(1, 0))

        self.status_badge = tk.Label(
            header,
            textvariable=self.status_text,
            bg=COLORS["panel_alt"],
            fg=self.status_color,
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            bd=1,
            relief="solid",
        )
        self.status_badge.grid(row=0, column=1, sticky="e")

    def build_metrics(self, parent: tk.Frame) -> None:
        metrics = tk.Frame(parent, bg=COLORS["bg"])
        metrics.grid(row=1, column=0, sticky="ew", pady=(14, 10))
        for column in range(4):
            metrics.grid_columnconfigure(column, weight=1, uniform="metrics")

        self.metric_card(metrics, 0, "Dados", self.metric_vars["dados"], "arquivos de entrada")
        self.metric_card(metrics, 1, "Config", self.metric_vars["config"], "arquivo de regras")
        self.metric_card(metrics, 2, "Saída", self.metric_vars["saida"], "arquivos gerados")
        self.metric_card(metrics, 3, "Abas", self.metric_vars["abas"], "planilhas no Excel")

    def metric_card(self, parent: tk.Frame, column: int, title: str, value: tk.StringVar, subtitle: str) -> None:
        card = tk.Frame(parent, bg=COLORS["panel"], bd=1, relief="solid", highlightthickness=1)
        card.configure(highlightbackground=COLORS["line"], highlightcolor=COLORS["line"])
        card.grid(row=0, column=column, sticky="ew", padx=(0 if column == 0 else 6, 0))

        tk.Label(
            card,
            text=title.upper(),
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", padx=12, pady=(10, 1))
        tk.Label(
            card,
            textvariable=value,
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Segoe UI", 18, "bold"),
        ).pack(anchor="w", padx=12)
        tk.Label(
            card,
            text=subtitle,
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        ).pack(anchor="w", padx=12, pady=(1, 10))

    def build_actions(self, parent: tk.Frame) -> None:
        actions = tk.Frame(parent, bg=COLORS["panel"], bd=1, relief="solid", highlightthickness=1)
        actions.configure(highlightbackground=COLORS["line"], highlightcolor=COLORS["line"])
        actions.grid(row=2, column=0, sticky="ew", pady=(0, 10))
        actions.grid_columnconfigure(0, weight=1)

        left = tk.Frame(actions, bg=COLORS["panel"])
        left.grid(row=0, column=0, sticky="ew", padx=12, pady=10)
        left.grid_columnconfigure(0, weight=1)

        tk.Label(
            left,
            text="Último arquivo",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).grid(row=0, column=0, sticky="w")
        tk.Label(
            left,
            textvariable=self.last_file_var,
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Segoe UI", 9),
        ).grid(row=1, column=0, sticky="w", pady=(2, 0))

        right = tk.Frame(actions, bg=COLORS["panel"])
        right.grid(row=0, column=1, sticky="e", padx=12, pady=10)

        self.run_button = self.make_button(right, "Gerar INV", self.start_generation, primary=True)
        self.run_button.pack(side="left", padx=(0, 6))
        self.make_button(right, "Arquivo", self.open_last_file).pack(side="left", padx=(0, 6))
        self.make_button(right, "Pasta", self.open_output_folder).pack(side="left", padx=(0, 6))
        self.make_button(right, "Atualizar", self.refresh_file_status).pack(side="left")

        self.progress = ttk.Progressbar(actions, mode="indeterminate", style="Inv.Horizontal.TProgressbar")
        self.progress.grid(row=1, column=0, columnspan=2, sticky="ew", padx=12, pady=(0, 10))

    def make_button(
        self,
        parent: tk.Frame,
        text: str,
        command,
        primary: bool = False,
    ) -> tk.Button:
        bg = COLORS["accent"] if primary else COLORS["panel_alt"]
        fg = "#061211" if primary else COLORS["text"]
        active_bg = COLORS["accent_dark"] if primary else "#1d2927"
        return tk.Button(
            parent,
            text=text,
            command=command,
            bg=bg,
            fg=fg,
            activebackground=active_bg,
            activeforeground=fg,
            bd=0,
            relief="flat",
            padx=12,
            pady=7,
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
        )

    def build_body(self, parent: tk.Frame) -> None:
        body = tk.Frame(parent, bg=COLORS["bg"])
        body.grid(row=3, column=0, sticky="nsew")
        body.grid_columnconfigure(0, weight=1)
        body.grid_columnconfigure(1, weight=2)
        body.grid_rowconfigure(0, weight=1)

        self.build_file_panel(body)
        self.build_log_panel(body)

    def build_file_panel(self, parent: tk.Frame) -> None:
        panel = tk.Frame(parent, bg=COLORS["panel"], bd=1, relief="solid", highlightthickness=1)
        panel.configure(highlightbackground=COLORS["line"], highlightcolor=COLORS["line"])
        panel.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        panel.grid_columnconfigure(0, weight=1)

        tk.Label(
            panel,
            text="ARQUIVOS",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=12, pady=(12, 2))
        tk.Label(
            panel,
            text="Entradas esperadas para a geração",
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Segoe UI", 11, "bold"),
        ).grid(row=1, column=0, sticky="w", padx=12, pady=(0, 8))

        rows = tk.Frame(panel, bg=COLORS["panel"])
        rows.grid(row=2, column=0, sticky="ew", padx=12)
        rows.grid_columnconfigure(0, weight=1)

        for index, (label, _, _) in enumerate(REQUIRED_FILES):
            name_var = tk.StringVar(value=label)
            status_var = tk.StringVar(value="")
            self.file_status_vars.append((name_var, status_var))
            self.file_status_row(rows, index, name_var, status_var)

        footer = tk.Frame(panel, bg=COLORS["panel_alt"])
        footer.grid(row=3, column=0, sticky="ew", padx=12, pady=(10, 12))
        footer.grid_columnconfigure(0, weight=1)

        tk.Label(
            footer,
            text="Destino",
            bg=COLORS["panel_alt"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=10, pady=(8, 1))
        tk.Label(
            footer,
            text=str(OUTPUT_DIR),
            bg=COLORS["panel_alt"],
            fg=COLORS["text"],
            font=("Segoe UI", 8),
            wraplength=230,
            justify="left",
        ).grid(row=1, column=0, sticky="w", padx=10, pady=(0, 8))

    def file_status_row(
        self,
        parent: tk.Frame,
        row: int,
        name_var: tk.StringVar,
        status_var: tk.StringVar,
    ) -> None:
        line = tk.Frame(parent, bg=COLORS["panel_alt"], bd=0)
        line.grid(row=row, column=0, sticky="ew", pady=(0, 5))
        line.grid_columnconfigure(0, weight=1)

        tk.Label(
            line,
            textvariable=name_var,
            bg=COLORS["panel_alt"],
            fg=COLORS["text"],
            font=("Segoe UI", 9, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=9, pady=(7, 1))
        tk.Label(
            line,
            textvariable=status_var,
            bg=COLORS["panel_alt"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8),
        ).grid(row=1, column=0, sticky="w", padx=9, pady=(0, 7))

    def build_log_panel(self, parent: tk.Frame) -> None:
        panel = tk.Frame(parent, bg=COLORS["panel"], bd=1, relief="solid", highlightthickness=1)
        panel.configure(highlightbackground=COLORS["line"], highlightcolor=COLORS["line"])
        panel.grid(row=0, column=1, sticky="nsew")
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(2, weight=1)

        tk.Label(
            panel,
            text="LOG",
            bg=COLORS["panel"],
            fg=COLORS["muted"],
            font=("Segoe UI", 8, "bold"),
        ).grid(row=0, column=0, sticky="w", padx=12, pady=(12, 2))
        tk.Label(
            panel,
            text="Execução da função principal",
            bg=COLORS["panel"],
            fg=COLORS["text"],
            font=("Segoe UI", 11, "bold"),
        ).grid(row=1, column=0, sticky="w", padx=12, pady=(0, 8))

        log_wrap = tk.Frame(panel, bg=COLORS["panel_alt"])
        log_wrap.grid(row=2, column=0, sticky="nsew", padx=12, pady=(0, 12))
        log_wrap.grid_columnconfigure(0, weight=1)
        log_wrap.grid_rowconfigure(0, weight=1)

        self.log_text = tk.Text(
            log_wrap,
            bg=COLORS["panel_alt"],
            fg=COLORS["text"],
            insertbackground=COLORS["text"],
            selectbackground="#24524b",
            relief="flat",
            bd=0,
            padx=10,
            pady=8,
            font=("Consolas", 9),
            wrap="word",
        )
        self.log_text.grid(row=0, column=0, sticky="nsew")

        scrollbar = ttk.Scrollbar(log_wrap, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)
        self.write_log("Interface pronta. Clique em Gerar INV para iniciar.\n")

    def refresh_file_status(self) -> None:
        data_count = len(list(DATA_DIR.glob("*.xlsx"))) if DATA_DIR.exists() else 0
        config_count = len(list(CONFIG_DIR.glob("*.xlsx"))) if CONFIG_DIR.exists() else 0
        output_count = len(list(OUTPUT_DIR.glob("*.xlsx"))) if OUTPUT_DIR.exists() else 0

        self.metric_vars["dados"].set(str(data_count))
        self.metric_vars["config"].set(str(config_count))
        self.metric_vars["saida"].set(str(output_count))

        for index, (_, directory, prefix) in enumerate(REQUIRED_FILES):
            files = self.matching_files(directory, prefix)
            _, status_var = self.file_status_vars[index]
            if files:
                status_var.set(f"{len(files)} arquivo(s) encontrado(s)")
            else:
                status_var.set("pendente")

        self.last_output_path = self.find_latest_output()
        self.last_file_var.set(self.format_last_file())

    def matching_files(self, directory: Path, prefix: str) -> list[Path]:
        if not directory.exists():
            return []
        return sorted(
            path for path in directory.iterdir()
            if path.is_file() and path.suffix.lower() == ".xlsx" and path.name.startswith(prefix)
        )

    def missing_inputs(self) -> list[str]:
        missing = []
        for label, directory, prefix in REQUIRED_FILES:
            if not self.matching_files(directory, prefix):
                missing.append(label)
        return missing

    def start_generation(self) -> None:
        if self.worker and self.worker.is_alive():
            return

        self.refresh_file_status()
        missing = self.missing_inputs()
        if missing:
            self.set_status("Entradas pendentes", COLORS["warning"])
            self.write_log("\nArquivos pendentes:\n")
            for label in missing:
                self.write_log(f"- {label}\n")
            messagebox.showwarning(APP_TITLE, "Existem arquivos de entrada pendentes. Verifique o painel ARQUIVOS.")
            return

        self.log_text.delete("1.0", "end")
        self.write_log(f"[{datetime.now():%H:%M:%S}] Iniciando geração...\n")
        self.set_status("Executando", COLORS["accent"])
        self.run_button.configure(state="disabled", text="Processando")
        self.progress.start(12)

        self.worker = threading.Thread(target=self.run_generation, daemon=True)
        self.worker.start()

    def run_generation(self) -> None:
        try:
            writer = QueueWriter(self.message_queue)
            with contextlib.redirect_stdout(writer):
                output_path = chamar_funcao()

            resolved_path = Path(output_path).resolve() if output_path else self.find_latest_output()
            self.message_queue.put(("success", resolved_path))
        except Exception:
            self.message_queue.put(("error", traceback.format_exc()))

    def process_queue(self) -> None:
        try:
            while True:
                kind, payload = self.message_queue.get_nowait()
                if kind == "log":
                    self.write_log(str(payload))
                elif kind == "success":
                    self.finish_success(payload)
                elif kind == "error":
                    self.finish_error(str(payload))
        except queue.Empty:
            pass
        finally:
            self.after(120, self.process_queue)

    def finish_success(self, payload: object) -> None:
        path = Path(payload) if payload else self.find_latest_output()
        self.last_output_path = path
        self.refresh_file_status()
        self.write_log(f"[{datetime.now():%H:%M:%S}] Arquivo gerado: {path}\n")
        self.set_status("Concluído", COLORS["success"])
        self.run_button.configure(state="normal", text="Gerar INV")
        self.progress.stop()
        messagebox.showinfo(APP_TITLE, "Processamento concluído com sucesso.")

    def finish_error(self, error_text: str) -> None:
        self.write_log("\nERRO NA EXECUÇÃO\n")
        self.write_log(error_text)
        self.set_status("Erro", COLORS["error"])
        self.run_button.configure(state="normal", text="Gerar INV")
        self.progress.stop()
        messagebox.showerror(APP_TITLE, "Não foi possível gerar o arquivo. Veja o LOG para detalhes.")

    def set_status(self, text: str, color: str) -> None:
        self.status_text.set(text)
        self.status_color = color
        self.status_badge.configure(fg=color)

    def write_log(self, text: str) -> None:
        self.log_text.insert("end", text)
        self.log_text.see("end")

    def find_latest_output(self) -> Path | None:
        if not OUTPUT_DIR.exists():
            return None
        files = sorted(OUTPUT_DIR.glob("*.xlsx"), key=lambda path: path.stat().st_mtime, reverse=True)
        return files[0] if files else None

    def format_last_file(self) -> str:
        if not self.last_output_path:
            return "Nenhum arquivo gerado ainda"
        modified = datetime.fromtimestamp(self.last_output_path.stat().st_mtime)
        return f"{self.last_output_path.name} - {modified:%d/%m/%Y %H:%M}"

    def open_output_folder(self) -> None:
        OUTPUT_DIR.mkdir(exist_ok=True)
        os.startfile(OUTPUT_DIR)

    def open_last_file(self) -> None:
        if not self.last_output_path or not self.last_output_path.exists():
            messagebox.showwarning(APP_TITLE, "Nenhum arquivo de saída foi encontrado.")
            return
        os.startfile(self.last_output_path)


if __name__ == "__main__":
    if "--gerar" in sys.argv:
        caminho = chamar_funcao()
        print(f"Arquivo gerado: {Path(caminho).resolve()}")
    else:
        app = GeradorInvApp()
        app.mainloop()
