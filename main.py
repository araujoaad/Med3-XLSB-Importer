import sys
import json
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path

APP_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))
if str(APP_DIR / "src") not in sys.path:
    sys.path.insert(0, str(APP_DIR / "src"))

from med3_reader import read_med3, export_json

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Med3 → XLSB Importer")
        self.geometry("780x570")
        self.minsize(700, 500)
        self.source = tk.StringVar()
        self.target = tk.StringVar()
        self.status = tk.StringVar(value="Selecione os dois ficheiros para começar.")
        self.sections = None
        self._ui()

    def _ui(self):
        outer = ttk.Frame(self, padding=18)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text="Med3 → XLSB Importer", font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(outer, text="Leitura e preparação segura do levantamento dimensional").pack(anchor="w", pady=(0, 16))

        self._file_row(outer, "Ficheiro Med3 (.xls / .xlsx)", self.source, self.pick_source)
        self._file_row(outer, "Ficheiro base (.xlsb)", self.target, self.pick_target)

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=12)
        ttk.Button(actions, text="Analisar ficheiro Med3", command=self.analyse).pack(side="left")
        ttk.Button(actions, text="Exportar relatório JSON", command=self.export).pack(side="left", padx=8)

        self.tree = ttk.Treeview(outer, columns=("rows", "status"), show="headings", height=14)
        self.tree.heading("rows", text="Registos")
        self.tree.heading("status", text="Estado")
        self.tree.column("rows", width=90, anchor="center")
        self.tree.column("status", width=480)
        self.tree.pack(fill="both", expand=True, pady=8)

        ttk.Label(outer, textvariable=self.status, wraplength=730).pack(anchor="w", pady=(8, 0))
        ttk.Label(
            outer,
            text="A escrita no XLSB está desativada nesta versão até validar o mapeamento dinâmico e os eventos VBA.",
            foreground="#9A5B00", wraplength=730
        ).pack(anchor="w", pady=(8, 0))

    def _file_row(self, parent, label, variable, command):
        frame = ttk.Frame(parent)
        frame.pack(fill="x", pady=5)
        ttk.Label(frame, text=label, width=28).pack(side="left")
        ttk.Entry(frame, textvariable=variable).pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(frame, text="Procurar…", command=command).pack(side="left")

    def pick_source(self):
        p = filedialog.askopenfilename(filetypes=[("Excel antigo", "*.xls"), ("Excel", "*.xlsx")])
        if p: self.source.set(p)

    def pick_target(self):
        p = filedialog.askopenfilename(filetypes=[("Excel binário", "*.xlsb")])
        if p: self.target.set(p)

    def analyse(self):
        if not self.source.get():
            messagebox.showwarning("Falta o ficheiro", "Escolha o ficheiro Med3.")
            return
        try:
            self.sections = read_med3(self.source.get())
            for item in self.tree.get_children():
                self.tree.delete(item)
            total = 0
            for name, section in self.sections.items():
                count = len(section["records"])
                total += count
                self.tree.insert("", "end", values=(count, name))
            self.status.set(f"Análise concluída: {len(self.sections)} secções e {total} linhas de dados encontradas.")
        except Exception as exc:
            messagebox.showerror("Erro na leitura", str(exc))

    def export(self):
        if not self.sections:
            messagebox.showinfo("Ainda sem análise", "Analise primeiro o ficheiro Med3.")
            return
        p = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("Relatório JSON", "*.json")],
            initialfile="relatorio_med3.json"
        )
        if p:
            try:
                export_json(self.sections, p)
                self.status.set(f"Relatório guardado: {p}")
            except Exception as exc:
                messagebox.showerror("Erro ao exportar", str(exc))

if __name__ == "__main__":
    App().mainloop()
