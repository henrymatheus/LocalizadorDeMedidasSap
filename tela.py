import csv
import queue
import threading
from pathlib import Path
from tkinter import END, BOTH, DISABLED, NORMAL, LEFT, RIGHT, X, Y, StringVar, Tk, Text
from tkinter import filedialog, messagebox, ttk

import pythoncom
import pywintypes

from main import DEFAULT_TRANSACTION, get_session, process_note, save_controls_dump


APP_DIR = Path(__file__).resolve().parent


def format_error(error):
    if isinstance(error, RuntimeError):
        return str(error)

    if isinstance(error, pywintypes.com_error):
        code = error.args[0] if error.args else None
        if code in (-2147023170, -2147023174, -2147417848):
            return "Conexao com o SAP foi perdida. Abra o SAP novamente e rode de novo."

        details = error.args[2] if len(error.args) > 2 else None
        source = details[1] if details and len(details) > 1 else "SAP"
        message = details[2] if details and len(details) > 2 else str(error)
        return f"{source}: {message}"

    return str(error)


class SapNotesApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Leitor de Notas SAP")
        self.root.geometry("800x720")
        self.root.minsize(800, 720)
        self.root.maxsize(800, 720)
        self.root.resizable(False, False)

        self.queue = queue.Queue()
        self.stop_requested = threading.Event()
        self.worker = None
        self.results = []

        self.transaction_var = StringVar(value=DEFAULT_TRANSACTION)
        self.status_var = StringVar(value="Pronto")

        self.setup_style()
        self.build_ui()
        self.root.after(150, self.consume_queue)

    def setup_style(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")

        self.root.configure(bg="#eef2f6")
        style.configure(".", font=("Segoe UI", 10), background="#eef2f6", foreground="#18212f")
        style.configure("Title.TLabel", font=("Segoe UI Semibold", 18), background="#eef2f6")
        style.configure("Hint.TLabel", foreground="#657184", background="#eef2f6")
        style.configure("Panel.TFrame", background="#ffffff", relief="flat")
        style.configure("Toolbar.TFrame", background="#eef2f6")
        style.configure("TButton", padding=(10, 7), font=("Segoe UI Semibold", 9))
        style.configure("Accent.TButton", background="#2563eb", foreground="#ffffff")
        style.map("Accent.TButton", background=[("active", "#1d4ed8"), ("disabled", "#9ca3af")])
        style.configure("Danger.TButton", background="#dc2626", foreground="#ffffff")
        style.map("Danger.TButton", background=[("active", "#b91c1c"), ("disabled", "#9ca3af")])
        style.configure("Treeview", rowheight=28, fieldbackground="#ffffff", background="#ffffff")
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 9))

    def build_ui(self):
        header = ttk.Frame(self.root, style="Toolbar.TFrame", padding=(20, 18, 20, 8))
        header.pack(fill=X)

        ttk.Label(header, text="Leitor de Notas SAP", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Cole as notas, configure os IDs quando precisar e rode uma por uma no SAP GUI aberto.",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        content = ttk.Frame(self.root, padding=(16, 8, 16, 16), style="Toolbar.TFrame")
        content.pack(fill=BOTH, expand=True)

        left = ttk.Frame(content, style="Panel.TFrame", padding=14, width=310)
        left.pack(side=LEFT, fill=Y)
        left.pack_propagate(False)

        ttk.Label(left, text="Notas", background="#ffffff", font=("Segoe UI Semibold", 12)).pack(anchor="w")
        ttk.Label(
            left,
            text="Uma por linha, ou separadas por espaço, vírgula ou ponto e vírgula.",
            background="#ffffff",
            foreground="#657184",
            wraplength=270,
        ).pack(anchor="w", pady=(2, 10))

        self.notes_text = Text(
            left,
            width=30,
            height=17,
            font=("Cascadia Mono", 10),
            relief="flat",
            borderwidth=1,
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            highlightcolor="#2563eb",
            padx=10,
            pady=10,
        )
        self.notes_text.pack(fill=Y, expand=True)

        config = ttk.Frame(left, style="Panel.TFrame")
        config.pack(fill=X, pady=(14, 0))

        self.add_readonly_value(config, "Transação", self.transaction_var)

        right = ttk.Frame(content, style="Panel.TFrame", padding=14)
        right.pack(side=RIGHT, fill=BOTH, expand=True, padx=(12, 0))

        actions = ttk.Frame(right, style="Panel.TFrame")
        actions.pack(fill=X)

        ttk.Label(actions, textvariable=self.status_var, background="#ffffff", foreground="#334155").pack(anchor="w")

        buttons = ttk.Frame(actions, style="Panel.TFrame")
        buttons.pack(fill=X, pady=(8, 0))
        self.stop_button = ttk.Button(
            buttons,
            text="Parar",
            style="Danger.TButton",
            command=self.request_stop,
            state=DISABLED,
        )
        self.stop_button.pack(side=RIGHT, padx=(8, 0))
        self.run_button = ttk.Button(buttons, text="Rodar notas", style="Accent.TButton", command=self.start_run)
        self.run_button.pack(side=RIGHT, padx=(8, 0))
        ttk.Button(buttons, text="Listar IDs", command=self.dump_screen_ids).pack(side=RIGHT)
        ttk.Button(buttons, text="Exportar", command=self.export_csv).pack(side=RIGHT, padx=(0, 8))

        columns = ("nota", "status", "descricao_situacao", "texto_medida")
        self.table = ttk.Treeview(right, columns=columns, show="headings", selectmode="browse")
        self.table.heading("nota", text="Nota")
        self.table.heading("status", text="Status")
        self.table.heading("descricao_situacao", text="Txt.descr.situação")
        self.table.heading("texto_medida", text="Texto descritivo medida")
        self.table.column("nota", width=82, anchor="w", stretch=False)
        self.table.column("status", width=64, anchor="w", stretch=False)
        self.table.column("descricao_situacao", width=130, anchor="w", stretch=True)
        self.table.column("texto_medida", width=150, anchor="w", stretch=True)
        self.table.pack(fill=BOTH, expand=True, pady=(12, 0))

    def add_entry(self, parent, label, variable):
        ttk.Label(parent, text=label, background="#ffffff", foreground="#475569").pack(anchor="w", pady=(10, 3))
        entry = ttk.Entry(parent, textvariable=variable)
        entry.pack(fill=X)
        return entry

    def add_readonly_value(self, parent, label, variable):
        ttk.Label(parent, text=label, background="#ffffff", foreground="#475569").pack(anchor="w", pady=(10, 3))
        ttk.Label(
            parent,
            textvariable=variable,
            background="#f8fafc",
            foreground="#18212f",
            padding=(8, 5),
            relief="solid",
            borderwidth=1,
        ).pack(fill=X)

    def parse_notes(self):
        raw = self.notes_text.get("1.0", END)
        for separator in [",", ";", "\t"]:
            raw = raw.replace(separator, "\n")
        return [item.strip() for item in raw.splitlines() if item.strip()]

    def start_run(self):
        notes = self.parse_notes()
        if not notes:
            messagebox.showwarning("Sem notas", "Cole pelo menos uma nota para rodar.")
            return

        self.results.clear()
        self.table.delete(*self.table.get_children())
        self.stop_requested.clear()
        self.set_running(True)
        self.status_var.set(f"Rodando 0 de {len(notes)} notas...")

        self.worker = threading.Thread(target=self.run_notes, args=(notes,), daemon=True)
        self.worker.start()

    def run_notes(self, notes):
        pythoncom.CoInitialize()
        try:
            session = get_session()
            total = len(notes)
            for index, note in enumerate(notes, start=1):
                if self.stop_requested.is_set():
                    break

                self.queue.put(("status", f"Rodando {index} de {total}: {note}"))
                try:
                    situation_description, measure_text = process_note(
                        session=session,
                        note=note,
                        transaction=self.transaction_var.get().strip(),
                    )
                    self.queue.put(("result", note, "OK", situation_description, measure_text))
                except Exception as error:
                    error_message = format_error(error)
                    self.queue.put(("result", note, "Erro", "", error_message))
                    if "SAP foi perdida" in error_message or "conectar ao SAP GUI" in error_message:
                        self.stop_requested.set()
                        break

            final_status = "Execução interrompida." if self.stop_requested.is_set() else "Execução finalizada."
            self.queue.put(("done", final_status))
        finally:
            pythoncom.CoUninitialize()

    def request_stop(self):
        self.stop_requested.set()
        self.status_var.set("Parando depois da nota atual...")

    def consume_queue(self):
        try:
            while True:
                event = self.queue.get_nowait()
                event_type = event[0]

                if event_type == "status":
                    self.status_var.set(event[1])
                elif event_type == "result":
                    _, note, status, situation_description, measure_text = event
                    self.results.append(
                        {
                            "nota": note,
                            "status": status,
                            "descricao_situacao": situation_description,
                            "texto_medida": measure_text,
                        }
                    )
                    self.table.insert("", END, values=(note, status, situation_description, measure_text))
                elif event_type == "done":
                    self.status_var.set(event[1])
                    self.set_running(False)
        except queue.Empty:
            pass

        self.root.after(150, self.consume_queue)

    def set_running(self, running):
        self.run_button.configure(state=DISABLED if running else NORMAL)
        self.stop_button.configure(state=NORMAL if running else DISABLED)

    def dump_screen_ids(self):
        file_path = APP_DIR / "sap_controles.txt"
        try:
            session = get_session()
            save_controls_dump(session, file_path)
        except Exception as error:
            messagebox.showerror("Erro ao listar IDs", format_error(error))
            return

        messagebox.showinfo("IDs salvos", f"Arquivo gerado:\n{file_path}")

    def export_csv(self):
        if not self.results:
            messagebox.showwarning("Sem resultados", "Rode as notas antes de exportar.")
            return

        file_path = filedialog.asksaveasfilename(
            title="Exportar resultados",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile="resultado_notas_sap.csv",
        )
        if not file_path:
            return

        with open(file_path, "w", newline="", encoding="utf-8-sig") as csv_file:
            writer = csv.DictWriter(
                csv_file,
                fieldnames=["nota", "status", "descricao_situacao", "texto_medida"],
                delimiter=";",
            )
            writer.writeheader()
            writer.writerows(self.results)

        messagebox.showinfo("Exportado", f"Resultado salvo em:\n{file_path}")


if __name__ == "__main__":
    root = Tk()
    app = SapNotesApp(root)
    root.mainloop()
