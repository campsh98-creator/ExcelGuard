"""Italian-language Tkinter desktop GUI for ExcelGuard."""

from __future__ import annotations

import ctypes
import os
import queue
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any

from excelguard import __version__
from excelguard.batch import discover_workbooks, run_batch
from excelguard.copilot.assistant_tab import AssistantWorkspace
from excelguard.copilot.gui_tab import _OLLAMA, CopilotWorkspace
from excelguard.models import (
    AnalysisResult,
    BatchSummary,
    CorrectionPlan,
    RulesConfig,
    WorkbookReport,
    WorkbookStatus,
)
from excelguard.pipeline import analyze_only
from excelguard.reporter import export_reports
from excelguard.rules import RulesConfigError, load_rules


def _enable_windows_dpi_awareness() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class ExcelGuardApp:
    """Main desktop GUI controller for ExcelGuard."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(
            f"ExcelGuard v{__version__} — Assistente AI Excel, Riparazione e Validazione"
        )
        self.root.geometry("1180x760")
        self.root.minsize(980, 640)
        self.root.configure(bg="#F8FAFC")

        self._queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._cancel_event = threading.Event()
        self._worker_thread: threading.Thread | None = None
        self._run_start_ts: float | None = None
        self.is_busy: bool = False

        self.selected_inputs: list[Path] = []
        self.discovered_files: list[Path] = []
        self.output_dir: Path = Path.cwd() / "ExcelGuard_Output"
        self.rules_path: Path | None = None
        self.last_analyses: list[tuple[AnalysisResult, CorrectionPlan]] = []
        self.last_summary: BatchSummary | None = None

        self.inputs_var = tk.StringVar(value="Nessun file o cartella selezionata")
        self.output_var = tk.StringVar(value=str(self.output_dir))
        self.rules_var = tk.StringVar(value="Nessun file regole (rilevamento automatico)")
        self.current_wb_var = tk.StringVar(value="Workbook corrente: —")
        self.elapsed_var = tk.StringVar(value="Tempo trascorso: 0.0 s")
        self.status_banner_var = tk.StringVar(
            value="Pronto. Seleziona file o cartelle Excel per iniziare (100% locale e offline)."
        )

        self.kpi_vars: dict[str, tk.StringVar] = {
            "analizzati": tk.StringVar(value="0"),
            "validati": tk.StringVar(value="0"),
            "gia_corretti": tk.StringVar(value="0"),
            "revisione": tk.StringVar(value="0"),
            "errori": tk.StringVar(value="0"),
        }

        self._setup_styles()
        self._build_ui()
        self._poll_job: str | None = self.root.after(80, self._poll_queue)
        self.root.bind("<Destroy>", self._on_destroy, add="+")

    def _setup_styles(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("TFrame", background="#F8FAFC")
        style.configure("Card.TFrame", background="#FFFFFF", relief="solid", borderwidth=1)
        style.configure(
            "Header.TLabel",
            background="#F8FAFC",
            foreground="#0F172A",
            font=("Segoe UI", 15, "bold"),
        )
        style.configure(
            "Sub.TLabel",
            background="#F8FAFC",
            foreground="#475569",
            font=("Segoe UI", 9),
        )
        style.configure(
            "Field.TLabel",
            background="#FFFFFF",
            foreground="#0F172A",
            font=("Segoe UI", 9, "bold"),
        )
        style.configure(
            "Value.TLabel",
            background="#FFFFFF",
            foreground="#334155",
            font=("Segoe UI", 9),
        )
        style.configure(
            "Primary.TButton",
            background="#2563EB",
            foreground="#FFFFFF",
            font=("Segoe UI", 9, "bold"),
            padding=(12, 6),
        )
        style.map(
            "Primary.TButton",
            background=[("active", "#1D4ED8"), ("disabled", "#94A3B8")],
            foreground=[("disabled", "#E2E8F0")],
        )
        style.configure("Action.TButton", font=("Segoe UI", 9), padding=(10, 6))
        style.configure(
            "KPIVal.TLabel",
            background="#FFFFFF",
            foreground="#0F172A",
            font=("Segoe UI", 16, "bold"),
        )
        style.configure(
            "KPITitle.TLabel",
            background="#FFFFFF",
            foreground="#64748B",
            font=("Segoe UI", 8, "bold"),
        )
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=24)
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

    def _build_ui(self) -> None:
        outer = ttk.Frame(self.root, padding=14)
        outer.pack(fill=tk.BOTH, expand=True)

        # Header
        hdr = ttk.Frame(outer)
        hdr.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(hdr, text="ExcelGuard", style="Header.TLabel").pack(side=tk.LEFT)
        ttk.Label(
            hdr,
            text=(
                f"  v{__version__}  |  Assistente AI Excel + Motore offline  |  "
                "Originali protetti SHA-256"
            ),
            style="Sub.TLabel",
        ).pack(side=tk.LEFT, pady=(4, 0))

        self.workspace_notebook = ttk.Notebook(outer)
        self.workspace_notebook.pack(fill=tk.BOTH, expand=True)

        self.tab_assistant_ws = ttk.Frame(self.workspace_notebook, padding=8)
        self.tab_repair_ws = ttk.Frame(self.workspace_notebook, padding=8)
        self.tab_copilot_ws = ttk.Frame(self.workspace_notebook, padding=8)
        self.workspace_notebook.add(self.tab_assistant_ws, text="Assistente AI Excel")
        self.workspace_notebook.add(self.tab_repair_ws, text="Controllo e Riparazione")
        self.workspace_notebook.add(self.tab_copilot_ws, text="Copilot Classico")

        self.assistant = AssistantWorkspace(
            self.tab_assistant_ws,
            root=self.root,
            default_output_dir=self.output_dir.parent / "ExcelGuard_Copilot_Output",
            workflows_dir=Path.cwd() / "ExcelGuard_Workflows",
        )
        self.copilot = CopilotWorkspace(
            self.tab_copilot_ws,
            root=self.root,
            default_output_dir=self.output_dir.parent / "ExcelGuard_Copilot_Output",
            workflows_dir=Path.cwd() / "ExcelGuard_Workflows",
        )

        # Input/Output Selection Card
        io_card = ttk.Frame(self.tab_repair_ws, style="Card.TFrame", padding=10)
        io_card.pack(fill=tk.X, pady=(0, 8))
        io_card.columnconfigure(1, weight=1)

        ttk.Label(io_card, text="Origine Excel:", style="Field.TLabel").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=3
        )
        ttk.Label(io_card, textvariable=self.inputs_var, style="Value.TLabel").grid(
            row=0, column=1, sticky=tk.W, pady=3
        )
        btn_in_box = ttk.Frame(io_card, style="Card.TFrame")
        btn_in_box.grid(row=0, column=2, sticky=tk.E, pady=2)
        ttk.Button(
            btn_in_box,
            text="Seleziona File Excel...",
            command=self._choose_files,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_in_box,
            text="Seleziona Cartella...",
            command=self._choose_folder,
            style="Action.TButton",
        ).pack(side=tk.LEFT)

        ttk.Label(io_card, text="Cartella Output:", style="Field.TLabel").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=3
        )
        ttk.Label(io_card, textvariable=self.output_var, style="Value.TLabel").grid(
            row=1, column=1, sticky=tk.W, pady=3
        )
        ttk.Button(
            io_card,
            text="Cambia Output...",
            command=self._choose_output,
            style="Action.TButton",
        ).grid(row=1, column=2, sticky=tk.E, pady=2)

        ttk.Label(io_card, text="Regole (opz.):", style="Field.TLabel").grid(
            row=2, column=0, sticky=tk.W, padx=(0, 8), pady=3
        )
        ttk.Label(io_card, textvariable=self.rules_var, style="Value.TLabel").grid(
            row=2, column=1, sticky=tk.W, pady=3
        )
        btn_rule_box = ttk.Frame(io_card, style="Card.TFrame")
        btn_rule_box.grid(row=2, column=2, sticky=tk.E, pady=2)
        ttk.Button(
            btn_rule_box,
            text="Carica Regole...",
            command=self._choose_rules,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_rule_box,
            text="Azzera",
            command=self._clear_rules,
            style="Action.TButton",
        ).pack(side=tk.LEFT)

        # Workflow Action Bar
        act_bar = ttk.Frame(self.tab_repair_ws)
        act_bar.pack(fill=tk.X, pady=(0, 8))
        self.btn_analyze = ttk.Button(
            act_bar, text="1. Analizza", command=self.start_analyze, style="Action.TButton"
        )
        self.btn_analyze.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_repair = ttk.Button(
            act_bar,
            text="2. Correggi e Valida",
            command=self.start_repair,
            style="Primary.TButton",
        )
        self.btn_repair.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_cancel = ttk.Button(
            act_bar,
            text="Annulla",
            command=self.cancel_processing,
            style="Action.TButton",
            state=tk.DISABLED,
        )
        self.btn_cancel.pack(side=tk.LEFT, padx=(0, 14))

        self.btn_open_out = ttk.Button(
            act_bar,
            text="Apri cartella output",
            command=self.open_output_folder,
            style="Action.TButton",
        )
        self.btn_open_out.pack(side=tk.RIGHT, padx=(6, 0))

        self.btn_export = ttk.Button(
            act_bar,
            text="Esporta report",
            command=lambda: self.export_report(interactive=True),
            style="Action.TButton",
            state=tk.DISABLED,
        )
        self.btn_export.pack(side=tk.RIGHT)

        # Progress & Status Strip
        prog_frame = ttk.Frame(self.tab_repair_ws, style="Card.TFrame", padding=10)
        prog_frame.pack(fill=tk.X, pady=(0, 8))
        prog_top = ttk.Frame(prog_frame, style="Card.TFrame")
        prog_top.pack(fill=tk.X)
        ttk.Label(prog_top, textvariable=self.current_wb_var, style="Field.TLabel").pack(
            side=tk.LEFT
        )
        ttk.Label(prog_top, textvariable=self.elapsed_var, style="Value.TLabel").pack(side=tk.RIGHT)
        self.progress = ttk.Progressbar(
            prog_frame, orient=tk.HORIZONTAL, mode="determinate", maximum=100
        )
        self.progress.pack(fill=tk.X, pady=(6, 4))
        ttk.Label(prog_frame, textvariable=self.status_banner_var, style="Value.TLabel").pack(
            anchor=tk.W
        )

        # KPI Cards
        kpi_row = ttk.Frame(self.tab_repair_ws)
        kpi_row.pack(fill=tk.X, pady=(0, 8))
        kpi_specs = [
            ("analizzati", "ANALIZZATI", "#0F172A"),
            ("validati", "VALIDATI", "#15803D"),
            ("gia_corretti", "GIÀ CORRETTI", "#0369A1"),
            ("revisione", "REVISIONE MANUALE", "#B45309"),
            ("errori", "ERRORI / DA VERIFICARE", "#B91C1C"),
        ]
        for idx, (key, title, color) in enumerate(kpi_specs):
            card = ttk.Frame(kpi_row, style="Card.TFrame", padding=(10, 6))
            card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0 if idx == 0 else 6, 0))
            ttk.Label(card, text=title, style="KPITitle.TLabel").pack(anchor=tk.W)
            lbl = tk.Label(
                card,
                textvariable=self.kpi_vars[key],
                bg="#FFFFFF",
                fg=color,
                font=("Segoe UI", 16, "bold"),
            )
            lbl.pack(anchor=tk.W)

        # Notebook Tabs
        self.notebook = ttk.Notebook(self.tab_repair_ws)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        self.tab_summary = ttk.Frame(self.notebook, padding=6)
        self.tab_findings = ttk.Frame(self.notebook, padding=6)
        self.tab_changes = ttk.Frame(self.notebook, padding=6)
        self.tab_manual = ttk.Frame(self.notebook, padding=6)

        self.notebook.add(self.tab_summary, text="Riepilogo")
        self.notebook.add(self.tab_findings, text="Problemi e Correzioni")
        self.notebook.add(self.tab_changes, text="Prima / Dopo")
        self.notebook.add(self.tab_manual, text="Revisione Manuale e Log")

        self.tree_summary = self._create_tree(
            self.tab_summary,
            columns=("file", "stato", "anomalie", "proposte", "applicate", "tempo", "esito"),
            headings={
                "file": ("Workbook", 220),
                "stato": ("Stato", 140),
                "anomalie": ("Anomalie", 80),
                "proposte": ("Correzioni Proposte", 130),
                "applicate": ("Applicate", 80),
                "tempo": ("Tempo", 70),
                "esito": ("Dettaglio Validazione", 360),
            },
        )
        self.tree_summary.tag_configure("VALIDATO", foreground="#15803D")
        self.tree_summary.tag_configure("GIA_CORRETTO", foreground="#0369A1")
        self.tree_summary.tag_configure("REVISIONE_MANUALE", foreground="#B45309")
        self.tree_summary.tag_configure("DA_VERIFICARE", foreground="#B91C1C")
        self.tree_summary.tag_configure("ERRORE", foreground="#B91C1C")

        self.tree_findings = self._create_tree(
            self.tab_findings,
            columns=("file", "tipo", "sev", "pos", "auto", "azione", "msg"),
            headings={
                "file": ("Workbook", 170),
                "tipo": ("Tipo", 140),
                "sev": ("Severità", 75),
                "pos": ("Posizione", 130),
                "auto": ("Auto-fix", 75),
                "azione": ("Azione Proposta", 150),
                "msg": ("Descrizione", 360),
            },
        )

        self.tree_changes = self._create_tree(
            self.tab_changes,
            columns=("file", "pos", "azione", "prima", "dopo", "val"),
            headings={
                "file": ("Workbook", 180),
                "pos": ("Posizione", 140),
                "azione": ("Azione", 180),
                "prima": ("Prima", 220),
                "dopo": ("Dopo", 220),
                "val": ("Validata", 80),
            },
        )

        # Manual review + execution log split
        manual_top = ttk.LabelFrame(
            self.tab_manual, text="File che richiedono revisione manuale", padding=6
        )
        manual_top.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        self.manual_text = tk.Text(
            manual_top, height=8, wrap=tk.WORD, font=("Consolas", 9), bg="#FFFBEB", fg="#78350F"
        )
        self.manual_text.pack(fill=tk.BOTH, expand=True)
        self.manual_text.configure(state=tk.DISABLED)

        log_bot = ttk.LabelFrame(self.tab_manual, text="Log di esecuzione", padding=6)
        log_bot.pack(fill=tk.BOTH, expand=True)
        self.log_text = tk.Text(
            log_bot, height=8, wrap=tk.WORD, font=("Consolas", 9), bg="#FFFFFF", fg="#0F172A"
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)
        self.log_text.configure(state=tk.DISABLED)

    def _create_tree(
        self,
        parent: ttk.Frame,
        columns: tuple[str, ...],
        headings: dict[str, tuple[str, int]],
    ) -> ttk.Treeview:
        container = ttk.Frame(parent)
        container.pack(fill=tk.BOTH, expand=True)
        tree = ttk.Treeview(container, columns=columns, show="headings")
        vsb = ttk.Scrollbar(container, orient=tk.VERTICAL, command=tree.yview)
        hsb = ttk.Scrollbar(container, orient=tk.HORIZONTAL, command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        for col in columns:
            label, width = headings[col]
            tree.heading(col, text=label)
            tree.column(col, width=width, anchor=tk.W)

        tree.grid(row=0, column=0, sticky=tk.NSEW)
        vsb.grid(row=0, column=1, sticky=tk.NS)
        hsb.grid(row=1, column=0, sticky=tk.EW)
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)
        return tree

    # ---------- Public programmable helpers (also used by E2E GUI tests) ----------

    def set_inputs(self, paths: list[Path]) -> None:
        self.selected_inputs = [Path(p) for p in paths]
        self.discovered_files = discover_workbooks(self.selected_inputs)
        if not self.discovered_files:
            self.inputs_var.set("Nessun file Excel trovato nella selezione")
        elif len(self.discovered_files) == 1:
            self.inputs_var.set(str(self.discovered_files[0]))
        else:
            self.inputs_var.set(
                f"{len(self.discovered_files)} workbook trovati "
                f"(primo: {self.discovered_files[0].name})"
            )
        if self.selected_inputs:
            default_out = (
                self.selected_inputs[0].parent
                if self.selected_inputs[0].is_file()
                else self.selected_inputs[0]
            ) / "ExcelGuard_Output"
            if not self.output_var.get() or self.output_dir == Path.cwd() / "ExcelGuard_Output":
                self.set_output_dir(default_out)
        self._append_log(f"Selezionati {len(self.discovered_files)} file Excel.")

    def set_output_dir(self, path: Path) -> None:
        self.output_dir = Path(path)
        self.output_var.set(str(self.output_dir))

    def set_rules_path(self, path: Path | None) -> None:
        self.rules_path = Path(path) if path is not None else None
        self.rules_var.set(
            str(self.rules_path)
            if self.rules_path
            else "Nessun file regole (rilevamento automatico)"
        )

    def pump_events(self) -> None:
        self.root.update_idletasks()
        self.root.update()
        self._drain_queue_once()
        self.assistant._drain_queue_once()
        self.copilot._drain_queue_once()

    # ---------- Dialog callbacks ----------

    def _choose_files(self) -> None:
        chosen = filedialog.askopenfilenames(
            title="Seleziona uno o più file Excel",
            filetypes=[("Workbook Excel", "*.xlsx *.xlsm *.xls *.xlsb"), ("Tutti i file", "*.*")],
        )
        if chosen:
            self.set_inputs([Path(p) for p in chosen])

    def _choose_folder(self) -> None:
        chosen = filedialog.askdirectory(title="Seleziona cartella contenente file Excel")
        if chosen:
            self.set_inputs([Path(chosen)])

    def _choose_output(self) -> None:
        chosen = filedialog.askdirectory(title="Seleziona cartella di output")
        if chosen:
            self.set_output_dir(Path(chosen))

    def _choose_rules(self) -> None:
        chosen = filedialog.askopenfilename(
            title="Seleziona file regole JSON",
            filetypes=[("File JSON", "*.json"), ("Tutti i file", "*.*")],
        )
        if chosen:
            self.set_rules_path(Path(chosen))

    def _clear_rules(self) -> None:
        self.set_rules_path(None)

    # ---------- Execution controls ----------

    def _load_active_rules(self) -> RulesConfig | None:
        try:
            return load_rules(self.rules_path)
        except RulesConfigError as exc:
            messagebox.showerror("Errore Regole", str(exc))
            return None

    def _clear_tables(self) -> None:
        for tree in (self.tree_summary, self.tree_findings, self.tree_changes):
            for iid in tree.get_children():
                tree.delete(iid)
        self.manual_text.configure(state=tk.NORMAL)
        self.manual_text.delete("1.0", tk.END)
        self.manual_text.configure(state=tk.DISABLED)
        for v in self.kpi_vars.values():
            v.set("0")

    def _set_running_state(self, running: bool) -> None:
        self.is_busy = running
        state_idle = tk.DISABLED if running else tk.NORMAL
        self.btn_analyze.configure(state=state_idle)
        self.btn_repair.configure(state=state_idle)
        self.btn_cancel.configure(state=tk.NORMAL if running else tk.DISABLED)
        if running:
            self.btn_export.configure(state=tk.DISABLED)
            self._run_start_ts = time.perf_counter()
            self.progress["value"] = 0
        else:
            self._run_start_ts = None

    def start_analyze(self) -> bool:
        if self.is_busy:
            return False
        if not self.discovered_files:
            messagebox.showwarning("Nessun file", "Seleziona prima almeno un file o una cartella.")
            return False
        rules = self._load_active_rules()
        if rules is None:
            return False

        self._clear_tables()
        self._cancel_event.clear()
        self.last_analyses = []
        self._set_running_state(True)
        self.status_banner_var.set("Analisi in corso...")

        files = list(self.discovered_files)

        def worker() -> None:
            results: list[tuple[AnalysisResult, CorrectionPlan]] = []
            total = len(files)
            try:
                for idx, fpath in enumerate(files, start=1):
                    if self._cancel_event.is_set():
                        break
                    self._queue.put(("current", (idx - 1, total, fpath.name)))
                    an, pl = analyze_only(fpath, rules=rules)
                    results.append((an, pl))
                    self._queue.put(("analyze_item", (idx, total, an, pl)))
                self._queue.put(("analyze_done", results))
            except Exception as exc:
                self._queue.put(("worker_error", str(exc)))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()
        return True

    def start_repair(self, *, use_com: bool = True) -> bool:
        if self.is_busy:
            return False
        if not self.discovered_files:
            messagebox.showwarning("Nessun file", "Seleziona prima almeno un file o una cartella.")
            return False
        rules = self._load_active_rules()
        if rules is None:
            return False

        self._clear_tables()
        self._cancel_event.clear()
        self.last_summary = None
        self._set_running_state(True)
        self.status_banner_var.set(
            "Elaborazione, correzione e validazione indipendente in corso..."
        )

        inputs = list(self.discovered_files)
        out_dir = self.output_dir

        def worker() -> None:
            try:
                summary = run_batch(
                    inputs=inputs,
                    output_dir=out_dir,
                    rules=rules,
                    use_com=use_com,
                    overwrite=False,
                    progress_cb=lambda idx, total, p, r: self._queue.put(
                        ("repair_progress", (idx, total, p.name, r))
                    ),
                    cancel_event=self._cancel_event,
                )
                self._queue.put(("repair_done", summary))
            except Exception as exc:
                self._queue.put(("worker_error", str(exc)))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()
        return True

    def cancel_processing(self) -> None:
        if self.is_busy:
            self._cancel_event.set()
            self.status_banner_var.set("Annullamento richiesto (completamento file corrente)...")
            self._append_log("Annullamento richiesto dall'utente.")

    def open_output_folder(self) -> None:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(self.output_dir))  # noqa: S606
        else:
            messagebox.showinfo("Output", f"Cartella output: {self.output_dir}")

    def export_report(
        self, *, target_dir: Path | None = None, interactive: bool = False
    ) -> tuple[Path, Path] | None:
        if self.last_summary is None:
            if interactive:
                messagebox.showinfo(
                    "Nessun report", "Esegui prima '2. Correggi e Valida' per generare il report."
                )
            return None
        md_path, json_path = export_reports(self.last_summary, output_dir=target_dir)
        self._append_log(f"Report esportati: {md_path.name}, {json_path.name}")
        if interactive:
            messagebox.showinfo(
                "Report esportato",
                f"Report salvati in:\n- {md_path}\n- {json_path}",
            )
        return md_path, json_path

    # ---------- Queue polling & UI updates ----------

    def _append_log(self, msg: str) -> None:
        stamp = time.strftime("%H:%M:%S")
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"[{stamp}] {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _append_manual(self, msg: str) -> None:
        self.manual_text.configure(state=tk.NORMAL)
        self.manual_text.insert(tk.END, msg + "\n")
        self.manual_text.configure(state=tk.DISABLED)

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is self.root and self._poll_job is not None:
            try:
                self.root.after_cancel(self._poll_job)
            except tk.TclError:
                pass
            self._poll_job = None

    def _poll_queue(self) -> None:
        self._drain_queue_once()
        if self._run_start_ts is not None:
            elapsed = time.perf_counter() - self._run_start_ts
            self.elapsed_var.set(f"Tempo trascorso: {elapsed:.1f} s")
        self._poll_job = self.root.after(80, self._poll_queue)

    def _drain_queue_once(self) -> None:
        while True:
            try:
                kind, payload = self._queue.get_nowait()
            except queue.Empty:
                break

            if kind == "current":
                idx, total, name = payload
                self.current_wb_var.set(f"Workbook corrente ({idx + 1}/{total}): {name}")

            elif kind == "analyze_item":
                idx, total, an, pl = payload
                self.last_analyses.append((an, pl))
                pct = (idx / total * 100.0) if total else 100.0
                self.progress["value"] = pct
                self.kpi_vars["analizzati"].set(str(idx))
                if pl.manual_review_findings or pl.blocked_reason:
                    prev = int(self.kpi_vars["revisione"].get())
                    self.kpi_vars["revisione"].set(str(prev + 1))

                stato = (
                    "ERRORE"
                    if pl.blocked_reason
                    else ("REVISIONE_MANUALE" if pl.manual_review_findings else "PRONTO")
                )
                self.tree_summary.insert(
                    "",
                    tk.END,
                    values=(
                        an.path.name,
                        stato,
                        len(an.findings),
                        len(pl.planned_fixes),
                        0,
                        f"{an.elapsed_seconds:.2f}s",
                        pl.blocked_reason or "Analisi completata",
                    ),
                    tags=(stato,),
                )
                for f in an.findings:
                    self.tree_findings.insert(
                        "",
                        tk.END,
                        values=(
                            an.path.name,
                            f.kind.value,
                            f.severity.value,
                            f"{f.sheet}!{f.location}",
                            "Sì" if f.auto_fixable else "No",
                            f.proposed_action.value if f.proposed_action else "Manuale",
                            f.message,
                        ),
                    )
                if pl.manual_review_findings:
                    self._append_manual(
                        f"• {an.path.name}: {len(pl.manual_review_findings)} elementi "
                        "richiedono revisione manuale."
                    )
                self._append_log(
                    f"Analisi {an.path.name}: {len(an.findings)} anomalie, "
                    f"{len(pl.planned_fixes)} correzioni proposte."
                )

            elif kind == "analyze_done":
                self.progress["value"] = 100
                self._set_running_state(False)
                self.current_wb_var.set("Workbook corrente: —")
                self.status_banner_var.set(
                    f"Analisi completata su {len(payload)} workbook. "
                    "Verifica le anomalie e premi '2. Correggi e Valida'."
                )

            elif kind == "repair_progress":
                idx, total, name, rep = payload
                if rep is None:
                    self.current_wb_var.set(f"Workbook corrente ({idx + 1}/{total}): {name}")
                else:
                    self._handle_repair_report(idx, total, rep)

            elif kind == "repair_done":
                summary: BatchSummary = payload
                self.last_summary = summary
                self.progress["value"] = 100
                self.elapsed_var.set(f"Tempo trascorso: {summary.elapsed_seconds:.2f} s")
                self._set_running_state(False)
                self.current_wb_var.set("Workbook corrente: —")
                self.btn_export.configure(state=tk.NORMAL)
                rev_cnt = summary.count_by_status(WorkbookStatus.REVISIONE_MANUALE)
                self.status_banner_var.set(
                    f"Completato in {summary.elapsed_seconds:.2f} s — "
                    f"Validati: {summary.count_by_status(WorkbookStatus.VALIDATO)}, "
                    f"Già corretti: {summary.count_by_status(WorkbookStatus.GIA_CORRETTO)}, "
                    f"Revisione manuale: {rev_cnt}, "
                    f"Errori: {summary.count_by_status(WorkbookStatus.ERRORE)}."
                )
                self._append_log(self.status_banner_var.get())

            elif kind == "worker_error":
                self._set_running_state(False)
                self.status_banner_var.set(f"Errore imprevisto: {payload}")
                self._append_log(f"ERRORE: {payload}")
                messagebox.showerror("Errore elaborazione", str(payload))

    def _handle_repair_report(self, idx: int, total: int, rep: WorkbookReport) -> None:
        pct = (idx / total * 100.0) if total else 100.0
        self.progress["value"] = pct
        self.kpi_vars["analizzati"].set(str(idx))

        if rep.status == WorkbookStatus.VALIDATO:
            self.kpi_vars["validati"].set(str(int(self.kpi_vars["validati"].get()) + 1))
        elif rep.status == WorkbookStatus.GIA_CORRETTO:
            self.kpi_vars["gia_corretti"].set(str(int(self.kpi_vars["gia_corretti"].get()) + 1))
        elif rep.status == WorkbookStatus.REVISIONE_MANUALE:
            self.kpi_vars["revisione"].set(str(int(self.kpi_vars["revisione"].get()) + 1))
        else:
            self.kpi_vars["errori"].set(str(int(self.kpi_vars["errori"].get()) + 1))

        self.tree_summary.insert(
            "",
            tk.END,
            values=(
                rep.source_path.name,
                rep.status.value,
                len(rep.findings),
                len(rep.planned_fixes),
                len(rep.applied_fixes),
                f"{rep.elapsed_seconds:.2f}s",
                rep.validation.summary,
            ),
            tags=(rep.status.value,),
        )

        for f in rep.findings:
            self.tree_findings.insert(
                "",
                tk.END,
                values=(
                    rep.source_path.name,
                    f.kind.value,
                    f.severity.value,
                    f"{f.sheet}!{f.location}",
                    "Sì" if f.auto_fixable else "No",
                    f.proposed_action.value if f.proposed_action else "Manuale",
                    f.message,
                ),
            )

        for ch in rep.changes:
            self.tree_changes.insert(
                "",
                tk.END,
                values=(
                    rep.source_path.name,
                    f"{ch.sheet}!{ch.location}",
                    ch.action,
                    ch.before or "",
                    ch.after or "",
                    "Sì" if ch.validated else "No",
                ),
            )

        if rep.status in (
            WorkbookStatus.REVISIONE_MANUALE,
            WorkbookStatus.DA_VERIFICARE,
            WorkbookStatus.ERRORE,
        ):
            self._append_manual(
                f"[{rep.status.value}] {rep.source_path.name}: {rep.validation.summary}"
            )
        self._append_log(
            f"{rep.source_path.name} -> {rep.status.value} ({rep.elapsed_seconds:.2f}s)"
        )


def main(*, show_copilot: bool = False, show_assistant: bool = True) -> None:
    _enable_windows_dpi_awareness()
    root = tk.Tk()
    app = ExcelGuardApp(root)
    if show_copilot:
        app.workspace_notebook.select(app.tab_copilot_ws)
        app.copilot.provider_var.set(_OLLAMA)
    elif show_assistant:
        app.workspace_notebook.select(app.tab_assistant_ws)
    root.mainloop()


if __name__ == "__main__":
    main()
