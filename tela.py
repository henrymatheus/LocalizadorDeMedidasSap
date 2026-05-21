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
    if isinstance(error, pywintypes.com_error):
        details = error.args[2] if len(error.args) > 2 else None
        source = details[1] if details and len(details) > 1 else "SAP"
        message = details[2] if details and len(details) > 2 else str(error)
        return f"{source}: {message}"

    return str(error)


class SapNotesApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Leitor de Notas SAP")
        self.root.geometry("1120x720")
        self.root.minsize(980, 620)

        self.queue = queue.Queue()
        self.stop_requested = threading.Event()
        self.worker = None
        self.results = []

        self.transaction_var = StringVar(value=DEFAULT_TRANSACTION)
        self.note_field_var = StringVar()
        self.description_field_var = StringVar()
        self.status_var = StringVar(value="Pronto")

        self.setup_style()
        self.build_ui()
        self.root.after(150, self.consume_queue)

    def setup_style(self):
        style = ttk.Style(self.root)
        style.theme_use("clam")

        self.root.configure(bg="#eef2f6")
        style.configure(".", font=("Segoe UI", 10), background="#eef2f6", foreground="#18212f")
        style.configure("Title.TLabel", font=("Segoe UI Semibold", 20), background="#eef2f6")
        style.configure("Hint.TLabel", foreground="#657184", background="#eef2f6")
        style.configure("Panel.TFrame", background="#ffffff", relief="flat")
        style.configure("Toolbar.TFrame", background="#eef2f6")
        style.configure("TButton", padding=(14, 8), font=("Segoe UI Semibold", 10))
        style.configure("Accent.TButton", background="#2563eb", foreground="#ffffff")
        style.map("Accent.TButton", background=[("active", "#1d4ed8"), ("disabled", "#9ca3af")])
        style.configure("Danger.TButton", background="#dc2626", foreground="#ffffff")
        style.map("Danger.TButton", background=[("active", "#b91c1c"), ("disabled", "#9ca3af")])
        style.configure("Treeview", rowheight=30, fieldbackground="#ffffff", background="#ffffff")
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 10))

    def build_ui(self):
        header = ttk.Frame(self.root, style="Toolbar.TFrame", padding=(24, 22, 24, 10))
        header.pack(fill=X)

        ttk.Label(header, text="Leitor de Notas SAP", style="Title.TLabel").pack(anchor="w")
        ttk.Label(
            header,
            text="Cole as notas, configure os IDs quando precisar e rode uma por uma no SAP GUI aberto.",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(4, 0))

        content = ttk.Frame(self.root, padding=(24, 10, 24, 18), style="Toolbar.TFrame")
        content.pack(fill=BOTH, expand=True)

        left = ttk.Frame(content, style="Panel.TFrame", padding=18)
        left.pack(side=LEFT, fill=Y)

        ttk.Label(left, text="Notas", background="#ffffff", font=("Segoe UI Semibold", 12)).pack(anchor="w")
        ttk.Label(
            left,
            text="Uma por linha, ou separadas por espaço, vírgula ou ponto e vírgula.",
            background="#ffffff",
            foreground="#657184",
            wraplength=320,
        ).pack(anchor="w", pady=(2, 10))

        self.notes_text = Text(
            left,
            width=38,
            height=18,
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
        config.pack(fill=X, pady=(16, 0))

        self.add_entry(config, "Transação", self.transaction_var)
        self.add_entry(config, "ID do campo Nota", self.note_field_var)
        self.add_entry(config, "ID manual do texto (opcional)", self.description_field_var)

        right = ttk.Frame(content, style="Panel.TFrame", padding=18)
        right.pack(side=RIGHT, fill=BOTH, expand=True, padx=(18, 0))

        actions = ttk.Frame(right, style="Panel.TFrame")
        actions.pack(fill=X)

        ttk.Label(actions, textvariable=self.status_var, background="#ffffff", foreground="#334155").pack(
            side=LEFT
        )
        self.stop_button = ttk.Button(
            actions,
            text="Parar",
            style="Danger.TButton",
            command=self.request_stop,
            state=DISABLED,
        )
        self.stop_button.pack(side=RIGHT, padx=(8, 0))
        self.run_button = ttk.Button(actions, text="Rodar notas", style="Accent.TButton", command=self.start_run)
        self.run_button.pack(side=RIGHT, padx=(8, 0))
        ttk.Button(actions, text="Listar IDs da tela", command=self.dump_screen_ids).pack(side=RIGHT)
        ttk.Button(actions, text="Exportar CSV", command=self.export_csv).pack(side=RIGHT, padx=(0, 8))

        columns = ("nota", "status", "descricao")
        self.table = ttk.Treeview(right, columns=columns, show="headings", selectmode="browse")
        self.table.heading("nota", text="Nota")
        self.table.heading("status", text="Status")
        self.table.heading("descricao", text="Txt.descr.situação")
        self.table.column("nota", width=140, anchor="w", stretch=False)
        self.table.column("status", width=130, anchor="w", stretch=False)
        self.table.column("descricao", width=620, anchor="w")
        self.table.pack(fill=BOTH, expand=True, pady=(14, 0))

    def add_entry(self, parent, label, variable):
        ttk.Label(parent, text=label, background="#ffffff", foreground="#475569").pack(anchor="w", pady=(10, 3))
        entry = ttk.Entry(parent, textvariable=variable)
        entry.pack(fill=X)
        return entry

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
                    description = process_note(
                        session=session,
                        note=note,
                        transaction=self.transaction_var.get().strip(),
                        note_field_id=self.note_field_var.get().strip(),
                        description_id=self.description_field_var.get().strip(),
                    )
                    self.queue.put(("result", note, "OK", description))
                except Exception as error:
                    self.queue.put(("result", note, "Erro", format_error(error)))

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
                    _, note, status, description = event
                    self.results.append({"nota": note, "status": status, "descricao": description})
                    self.table.insert("", END, values=(note, status, description))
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
            writer = csv.DictWriter(csv_file, fieldnames=["nota", "status", "descricao"], delimiter=";")
            writer.writeheader()
            writer.writerows(self.results)

        messagebox.showinfo("Exportado", f"Resultado salvo em:\n{file_path}")


if __name__ == "__main__":
    root = Tk()
    app = SapNotesApp(root)
    root.mainloop()
