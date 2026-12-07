"""Desktop Tkinter Copilot workspace for ExcelGuard."""

from __future__ import annotations

import json
import os
import queue
import sys
import threading
import time
import tkinter as tk
from dataclasses import replace
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any
from zipfile import BadZipFile

import openpyxl

from excelguard.copilot.document_loader import DocumentLoadError, load_instruction_document
from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.groq_llm import plan_with_groq, store_api_key
from excelguard.copilot.local_llm import (
    LOCAL_MODELS,
    LocalLLMStatus,
    detect_local_llm,
    plan_with_local_llm,
)
from excelguard.copilot.models import CopilotRunResult, ExecutionPlan, WorkbookProfile
from excelguard.copilot.parser import parse_instructions
from excelguard.copilot.privacy import Disclosure, PrivacyError
from excelguard.copilot.profiler import profile_workbook
from excelguard.copilot.requirements import uses_reviewed_report
from excelguard.copilot.structured import plan_structured
from excelguard.copilot.workflows import (
    BUILTIN_TEMPLATES,
    SavedWorkflow,
    list_workflows,
    load_verified_cache,
    load_workflow,
    rebind_workflow_to_workbooks,
    save_workflow,
    verified_cache_key,
)
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import sha256_file

_PYTHON = "Deterministico · Python"
_OLLAMA = "Offline · Ollama"
_GROQ = "Online · Groq"


class CopilotWorkspace:
    """Excel Copilot tab with local execution and optional Groq planning."""

    def __init__(
        self,
        parent: ttk.Frame,
        *,
        root: tk.Tk,
        default_output_dir: Path,
        workflows_dir: Path,
    ) -> None:
        self.parent = parent
        self.root = root
        self.output_dir = Path(default_output_dir)
        self.workflows_dir = Path(workflows_dir)

        self._queue: queue.Queue[tuple[str, Any]] = queue.Queue()
        self._worker_thread: threading.Thread | None = None
        self.is_busy: bool = False

        self.workbooks: list[Path] = []
        self.profiles: list[WorkbookProfile] = []
        self.attached_doc_path: Path | None = None
        self.attached_doc_text: str = ""
        self.current_plan: ExecutionPlan | None = None
        self.last_result: CopilotRunResult | None = None
        self._revision = 0
        self._planned_inputs: tuple[Any, ...] | None = None
        self._active_workflow: SavedWorkflow | None = None
        self._closed = threading.Event()
        self._cache_dir = self.workflows_dir / ".verified"
        self._llm_status: LocalLLMStatus = detect_local_llm(probe_server=False)

        self.workbooks_var = tk.StringVar(value="Nessun workbook selezionato")
        self.schema_var = tk.StringVar(value="Colonne rilevate: —")
        self.output_dir_var = tk.StringVar(value=str(self.output_dir))
        self.mode_var = tk.StringVar(value="new_workbook")
        self.doc_var = tk.StringVar(value="Nessun documento allegato (PDF, DOCX, TXT, MD)")
        self.use_local_llm_var = tk.BooleanVar(value=False)
        self.legacy_llm_var = tk.BooleanVar(value=False)
        self.provider_var = tk.StringVar(value=_PYTHON)
        self.disclosure_var = tk.StringVar(value=Disclosure.SCHEMA)
        self.authorize_sample_var = tk.BooleanVar(value=False)
        self.model_var = tk.StringVar(value=LOCAL_MODELS[0])
        self.source_sheet_var = tk.StringVar()
        self.profile_workbook_var = tk.StringVar()
        self.llm_status_var = tk.StringVar(value=self._llm_status.detail)
        self.template_var = tk.StringVar(value="")
        self.workflow_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(
            value=(
                "Carica uno o più file Excel, scrivi o allega le istruzioni, "
                "poi premi '1. Anteprima Piano'."
            )
        )

        self.kpi_vars: dict[str, tk.StringVar] = {
            "output_file": tk.StringVar(value="—"),
            "filtered_rows": tk.StringVar(value="0"),
            "summary_rows": tk.StringVar(value="0"),
            "validation": tk.StringVar(value="—"),
        }

        self._saved_workflow_map: dict[str, Path] = {}
        self._build_ui()
        for setting in (
            self.mode_var, self.use_local_llm_var, self.legacy_llm_var,
            self.model_var, self.output_dir_var, self.provider_var, self.disclosure_var,
            self.authorize_sample_var,
        ):
            setting.trace_add("write", self._invalidate_plan)
        self.instruction_text.bind("<<Modified>>", self._on_instruction_modified)
        self._refresh_saved_workflows()
        self._poll_job: str | None = self.root.after(80, self._poll_queue)
        self.parent.bind("<Destroy>", self._on_destroy, add="+")

    def _build_ui(self) -> None:
        # 1. Input Workbooks + Output Mode Card
        top_card = ttk.Frame(self.parent, style="Card.TFrame", padding=10)
        top_card.pack(fill=tk.X, pady=(0, 8))
        top_card.columnconfigure(1, weight=1)

        ttk.Label(top_card, text="Workbook Excel:", style="Field.TLabel").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        ttk.Label(top_card, textvariable=self.workbooks_var, style="Value.TLabel").grid(
            row=0, column=1, sticky=tk.W, pady=2
        )
        wb_btns = ttk.Frame(top_card, style="Card.TFrame")
        wb_btns.grid(row=0, column=2, sticky=tk.E, pady=2)
        ttk.Button(
            wb_btns,
            text="Aggiungi Workbook...",
            command=self._choose_workbooks,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            wb_btns,
            text="Azzera",
            command=self.clear_workbooks,
            style="Action.TButton",
        ).pack(side=tk.LEFT)

        ttk.Label(top_card, text="Schema rilevato:", style="Field.TLabel").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        ttk.Label(top_card, textvariable=self.schema_var, style="Value.TLabel").grid(
            row=1, column=1, columnspan=2, sticky=tk.W, pady=2
        )

        ttk.Label(top_card, text="Output & Modalità:", style="Field.TLabel").grid(
            row=2, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        out_mid = ttk.Frame(top_card, style="Card.TFrame")
        out_mid.grid(row=2, column=1, sticky=tk.EW, pady=2)
        ttk.Label(out_mid, textvariable=self.output_dir_var, style="Value.TLabel").pack(
            side=tk.LEFT
        )
        mode_box = ttk.Frame(top_card, style="Card.TFrame")
        mode_box.grid(row=2, column=2, sticky=tk.E, pady=2)
        ttk.Radiobutton(
            mode_box,
            text="Nuovo Workbook",
            value="new_workbook",
            variable=self.mode_var,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Radiobutton(
            mode_box,
            text="Trasforma Esistente",
            value="transform_existing",
            variable=self.mode_var,
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            mode_box,
            text="Cartella Output...",
            command=self._choose_output_dir,
            style="Action.TButton",
        ).pack(side=tk.LEFT)

        ttk.Label(top_card, text="Foglio sorgente:", style="Field.TLabel").grid(
            row=3, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        sheet_controls = ttk.Frame(top_card, style="Card.TFrame")
        sheet_controls.grid(row=3, column=1, columnspan=2, sticky=tk.W)
        self.combo_profile_workbook = ttk.Combobox(
            sheet_controls, textvariable=self.profile_workbook_var, state="readonly", width=28
        )
        self.combo_profile_workbook.pack(side=tk.LEFT, padx=(0, 6))
        self.combo_profile_workbook.bind("<<ComboboxSelected>>", self._refresh_sheet_picker)
        self.combo_source_sheet = ttk.Combobox(
            sheet_controls, textvariable=self.source_sheet_var, state="readonly", width=28
        )
        self.combo_source_sheet.pack(side=tk.LEFT)
        self.combo_source_sheet.bind("<<ComboboxSelected>>", self._select_source_sheet)

        # 2. Instructions & Workflows Card
        instr_card = ttk.Frame(self.parent, style="Card.TFrame", padding=10)
        instr_card.pack(fill=tk.X, pady=(0, 8))

        wf_row = ttk.Frame(instr_card, style="Card.TFrame")
        wf_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(wf_row, text="Modelli Pronti:", style="Field.TLabel").pack(side=tk.LEFT)
        self.combo_templates = ttk.Combobox(
            wf_row,
            textvariable=self.template_var,
            values=list(BUILTIN_TEMPLATES.keys()),
            state="readonly",
            width=36,
        )
        self.combo_templates.pack(side=tk.LEFT, padx=(6, 6))
        ttk.Button(
            wf_row,
            text="Usa Modello",
            command=self._apply_builtin_template,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(wf_row, text="Workflow Salvati:", style="Field.TLabel").pack(side=tk.LEFT)
        self.combo_workflows = ttk.Combobox(
            wf_row,
            textvariable=self.workflow_var,
            values=[],
            state="readonly",
            width=26,
        )
        self.combo_workflows.pack(side=tk.LEFT, padx=(6, 6))
        ttk.Button(
            wf_row,
            text="Carica Workflow",
            command=self._load_selected_workflow,
            style="Action.TButton",
        ).pack(side=tk.LEFT)

        ttk.Label(
            instr_card,
            text="Istruzioni in linguaggio naturale (Italiano o Inglese):",
            style="Field.TLabel",
        ).pack(anchor=tk.W)
        self.instruction_text = tk.Text(
            instr_card, height=4, wrap=tk.WORD, font=("Segoe UI", 9), bg="#FFFFFF", fg="#0F172A"
        )
        self.instruction_text.pack(fill=tk.X, pady=(4, 6))

        doc_row = ttk.Frame(instr_card, style="Card.TFrame")
        doc_row.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            doc_row,
            text="Allega Documento (PDF/DOCX/TXT/MD)...",
            command=self._choose_document,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            doc_row,
            text="Rimuovi Allegato",
            command=self.clear_attached_document,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(doc_row, textvariable=self.doc_var, style="Value.TLabel").pack(side=tk.LEFT)

        ai_row = ttk.Frame(instr_card, style="Card.TFrame")
        ai_row.pack(fill=tk.X)
        ttk.Label(ai_row, text="Provider AI").pack(side=tk.LEFT, padx=(0, 5))
        ttk.Combobox(
            ai_row, textvariable=self.provider_var, values=(_PYTHON, _OLLAMA, _GROQ),
            width=23, state="readonly",
        ).pack(side=tk.LEFT, padx=(0, 8))
        self.combo_model = ttk.Combobox(
            ai_row, textvariable=self.model_var, values=LOCAL_MODELS, state="readonly", width=19
        )
        self.combo_model.pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            ai_row,
            text="Verifica Ollama",
            command=self.refresh_local_llm_status,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(ai_row, textvariable=self.llm_status_var, style="Value.TLabel").pack(side=tk.LEFT)
        ttk.Checkbutton(
            ai_row, text="Compatibilità v0.3", variable=self.legacy_llm_var,
        ).pack(side=tk.RIGHT)
        privacy_row = ttk.Frame(instr_card, style="Card.TFrame")
        privacy_row.pack(fill=tk.X, pady=(4, 0))
        ttk.Label(privacy_row, text="Privacy Groq").pack(side=tk.LEFT, padx=(0, 5))
        ttk.Combobox(
            privacy_row, textvariable=self.disclosure_var, values=tuple(Disclosure),
            width=24, state="readonly",
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Checkbutton(
            privacy_row, text="Autorizzo il campione selezionato",
            variable=self.authorize_sample_var,
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            privacy_row, text="Configura chiave Groq", command=self._configure_groq_key,
        ).pack(side=tk.LEFT)

        # 3. Action Bar
        act_bar = ttk.Frame(self.parent)
        act_bar.pack(fill=tk.X, pady=(0, 6))
        self.btn_preview = ttk.Button(
            act_bar, text="1. Anteprima Piano", command=self.request_preview, style="Action.TButton"
        )
        self.btn_preview.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_execute = ttk.Button(
            act_bar,
            text="2. Esegui e Genera Excel",
            command=self.start_execute,
            style="Primary.TButton",
        )
        self.btn_execute.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_save_wf = ttk.Button(
            act_bar,
            text="Salva come Workflow...",
            command=self._save_workflow_dialog,
            style="Action.TButton",
        )
        self.btn_save_wf.pack(side=tk.LEFT, padx=(0, 12))

        self.btn_open_file = ttk.Button(
            act_bar,
            text="Apri File Generato",
            command=self.open_generated_file,
            style="Action.TButton",
            state=tk.DISABLED,
        )
        self.btn_open_file.pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(
            act_bar,
            text="Apri Cartella Output",
            command=self.open_output_folder,
            style="Action.TButton",
        ).pack(side=tk.RIGHT)

        ttk.Label(self.parent, textvariable=self.status_var, style="Sub.TLabel").pack(
            anchor=tk.W, pady=(0, 6)
        )

        # 4. Results & Preview Sub-Notebook
        self.sub_notebook = ttk.Notebook(self.parent)
        self.sub_notebook.pack(fill=tk.BOTH, expand=True)

        self.tab_plan = ttk.Frame(self.sub_notebook, padding=6)
        self.tab_results = ttk.Frame(self.sub_notebook, padding=6)
        self.tab_val_log = ttk.Frame(self.sub_notebook, padding=6)

        self.sub_notebook.add(self.tab_plan, text="Anteprima Piano")
        self.sub_notebook.add(self.tab_results, text="Risultati e Riepilogo")
        self.sub_notebook.add(self.tab_val_log, text="Validazione e Log")

        # Plan Tree + Ambiguities
        plan_top = ttk.Frame(self.tab_plan)
        plan_top.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        self.tree_plan = self._create_tree(
            plan_top,
            columns=("step", "op", "desc", "params"),
            headings={
                "step": ("#", 45),
                "op": ("Operazione", 170),
                "desc": ("Descrizione", 360),
                "params": ("Parametri", 480),
            },
        )
        amb_frame = ttk.LabelFrame(
            self.tab_plan, text="Ambiguità, Avvisi e Richieste Non Supportate", padding=4
        )
        amb_frame.pack(fill=tk.X)
        self.plan_notes_text = tk.Text(
            amb_frame, height=4, wrap=tk.WORD, font=("Consolas", 9), bg="#FFFBEB", fg="#78350F"
        )
        self.plan_notes_text.pack(fill=tk.X)
        self.plan_notes_text.configure(state=tk.DISABLED)

        # Results KPIs + Table
        kpi_strip = ttk.Frame(self.tab_results)
        kpi_strip.pack(fill=tk.X, pady=(0, 6))
        for idx, (k, title) in enumerate(
            [
                ("output_file", "FILE GENERATO"),
                ("filtered_rows", "RECORD FILTRATI"),
                ("summary_rows", "RIGHE RIEPILOGO"),
                ("validation", "VALIDAZIONE"),
            ]
        ):
            card = ttk.Frame(kpi_strip, style="Card.TFrame", padding=(8, 4))
            card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0 if idx == 0 else 6, 0))
            ttk.Label(card, text=title, style="KPITitle.TLabel").pack(anchor=tk.W)
            ttk.Label(card, textvariable=self.kpi_vars[k], style="Field.TLabel").pack(anchor=tk.W)

        self.results_container = ttk.Frame(self.tab_results)
        self.results_container.pack(fill=tk.BOTH, expand=True)
        self.tree_results = self._create_tree(
            self.results_container,
            columns=("col1", "col2", "col3"),
            headings={"col1": ("Gruppo", 200), "col2": ("Conteggio", 140), "col3": ("Valore", 180)},
        )

        # Validation Tree + Log
        val_top = ttk.Frame(self.tab_val_log)
        val_top.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        self.tree_validation = self._create_tree(
            val_top,
            columns=("check", "esito", "dettaglio"),
            headings={
                "check": ("Verifica Indipendente", 220),
                "esito": ("Esito", 90),
                "dettaglio": ("Dettaglio", 680),
            },
        )
        log_box = ttk.LabelFrame(self.tab_val_log, text="Log Copilot", padding=4)
        log_box.pack(fill=tk.BOTH, expand=True)
        diagnostic_actions = ttk.Frame(log_box)
        diagnostic_actions.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            diagnostic_actions, text="Copia diagnostica", command=self.copy_diagnostics,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            diagnostic_actions, text="Copia diagnostica Groq sanificata",
            command=self.copy_groq_diagnostics,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            diagnostic_actions, text="Esporta diagnostica…", command=self.export_diagnostics,
        ).pack(side=tk.LEFT)
        self.log_text = tk.Text(
            log_box, height=5, wrap=tk.WORD, font=("Consolas", 9), bg="#FFFFFF", fg="#0F172A"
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
            lbl, width = headings[col]
            tree.heading(col, text=lbl)
            tree.column(col, width=width, anchor=tk.W)
        tree.grid(row=0, column=0, sticky=tk.NSEW)
        vsb.grid(row=0, column=1, sticky=tk.NS)
        hsb.grid(row=1, column=0, sticky=tk.EW)
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)
        return tree

    # ---------- Programmable API (used by GUI and E2E acceptance tests) ----------

    def _invalidate_plan(self, *_args: Any) -> None:
        self.current_plan = None
        self._planned_inputs = None
        self._revision += 1
        self.last_result = None
        self.btn_open_file.configure(state=tk.DISABLED)
        for key, var in self.kpi_vars.items():
            var.set("0" if key.endswith("rows") else "—")
        self.tree_plan.delete(*self.tree_plan.get_children())
        self.tree_results.delete(*self.tree_results.get_children())
        self.tree_validation.delete(*self.tree_validation.get_children())
        self.plan_notes_text.configure(state=tk.NORMAL)
        self.plan_notes_text.delete("1.0", tk.END)
        self.plan_notes_text.configure(state=tk.DISABLED)
        self.status_var.set("Input modificati. Genera una nuova anteprima.")

    def _on_instruction_modified(self, _event: tk.Event) -> None:
        if self.instruction_text.edit_modified():
            self.instruction_text.edit_modified(False)
            if (
                self._active_workflow
                and self.get_instruction_text()
                != self._active_workflow.plan.raw_instruction.strip()
            ):
                self._active_workflow = None
            if self._planned_inputs is None or self._planned_inputs != self._inputs():
                self._invalidate_plan()

    def _inputs(self) -> tuple[Any, ...]:
        return (
            self.get_instruction_text(),
            self.attached_doc_text,
            self.mode_var.get(),
            self._provider(),
            self.disclosure_var.get(),
            self.authorize_sample_var.get(),
            self.legacy_llm_var.get(),
            self.model_var.get(),
            self.output_dir_var.get(),
            tuple(
                (profile.path, profile.sha256, profile.selected_sheet) for profile in self.profiles
            ),
        )

    def _provider(self) -> str:
        selected = self.provider_var.get()
        if selected == _PYTHON and self.use_local_llm_var.get():
            return _OLLAMA  # Preserve the programmable desktop entry point from v0.4.
        return selected

    def _refresh_sheet_picker(self, _event: tk.Event | None = None) -> None:
        index = self.combo_profile_workbook.current()
        if index < 0:
            self.combo_source_sheet.configure(values=())
            self.source_sheet_var.set("")
            self.schema_var.set("—")
            return
        profile = self.profiles[index]
        self.combo_source_sheet.configure(values=("Automatico", *(s.name for s in profile.sheets)))
        found = next(
            (i for i, s in enumerate(profile.sheets, 1) if s.name == profile.selected_sheet), 0
        )
        self.combo_source_sheet.current(found)
        selected = next((s for s in profile.sheets if s.name == profile.selected_sheet), None)
        if selected is None:
            self.schema_var.set(
                f"{len(profile.sheets)} fogli analizzati. Il piano mostrerà il foglio scelto."
            )
        else:
            columns = ", ".join(selected.column_names)
            self.schema_var.set(
                f"Intestazione riga {selected.header_row} · "
                f"{selected.row_count} righe · {columns[:120]}"
            )

    def _select_source_sheet(self, _event: tk.Event | None = None) -> None:
        index = self.combo_profile_workbook.current()
        sheet_index = self.combo_source_sheet.current()
        if index < 0 or sheet_index < 0:
            return
        profile = self.profiles[index]
        sheet = profile.sheets[sheet_index - 1].name if sheet_index else None
        self.profiles[index] = replace(profile, selected_sheet=sheet)
        self._invalidate_plan()
        self._refresh_sheet_picker()

    def set_workbooks(self, paths: list[Path]) -> None:
        self._invalidate_plan()
        try:
            self.profiles = [profile_workbook(Path(path)) for path in paths]
        except (
            OSError,
            ValueError,
            openpyxl.utils.exceptions.InvalidFileException,
            BadZipFile,
        ) as exc:
            self.profiles = []
            messagebox.showwarning("Workbook non disponibile", str(exc))
        self.workbooks = [profile.path for profile in self.profiles]
        self.combo_profile_workbook.configure(values=tuple(p.path.name for p in self.profiles))
        if self.profiles:
            self.combo_profile_workbook.current(0)
            self.workbooks_var.set(
                str(self.workbooks[0])
                if len(self.workbooks) == 1
                else f"{len(self.workbooks)} workbook"
            )
            self._append_log(f"Caricati {len(self.workbooks)} workbook nel Copilot.")
        else:
            self.profile_workbook_var.set("")
            self.workbooks_var.set("Nessun workbook selezionato")
        self._refresh_sheet_picker()

    def clear_workbooks(self) -> None:
        self.set_workbooks([])

    def set_output_dir(self, path: Path) -> None:
        self.output_dir = Path(path)
        self.output_dir_var.set(str(self.output_dir))

    def set_mode(self, mode: str) -> None:
        if mode in ("new_workbook", "transform_existing"):
            self.mode_var.set(mode)

    def set_instruction_text(self, text: str) -> None:
        self._active_workflow = None
        self.instruction_text.delete("1.0", tk.END)
        self.instruction_text.insert("1.0", text)
        self.instruction_text.edit_modified(False)
        self._invalidate_plan()

    def get_instruction_text(self) -> str:
        return self.instruction_text.get("1.0", tk.END).strip()

    def attach_instruction_document(self, path: Path) -> bool:
        try:
            loaded = load_instruction_document(Path(path))
        except DocumentLoadError as exc:
            messagebox.showerror("Errore Documento Istruzioni", str(exc))
            return False
        self._active_workflow = None
        self.attached_doc_path = loaded.path
        self.attached_doc_text = loaded.text
        self._invalidate_plan()
        self.doc_var.set(
            f"Allegato: {loaded.path.name} ({loaded.format.upper()}, {loaded.char_count} caratteri)"
        )
        self._append_log(f"Allegato documento istruzioni: {loaded.path.name}")
        return True

    def clear_attached_document(self) -> None:
        self._active_workflow = None
        self._invalidate_plan()
        self.attached_doc_path = None
        self.attached_doc_text = ""
        self.doc_var.set("Nessun documento allegato (PDF, DOCX, TXT, MD)")

    def refresh_local_llm_status(self) -> LocalLLMStatus:
        self._llm_status = detect_local_llm(probe_server=True)
        self.llm_status_var.set(self._llm_status.detail)
        self._append_log(f"Verifica Ollama locale: {self._llm_status.detail}")
        return self._llm_status

    def _configure_groq_key(self) -> None:
        value = simpledialog.askstring(
            "Chiave Groq", "Chiave API dell'organizzazione Groq Cloud Free",
            parent=self.root, show="*",
        )
        if value is None:
            return
        try:
            store_api_key(value)
        except PrivacyError as exc:
            messagebox.showerror("Chiave Groq", str(exc), parent=self.root)
        else:
            self.status_var.set("Chiave salvata in Gestione credenziali di Windows.")

    def _request_payload_approval(self, revision: int, payload: str, mode: Disclosure) -> bool:
        decision = threading.Event()
        approved: list[bool] = []
        self._queue.put(("groq_preview", (revision, payload, mode, decision, approved)))
        while not decision.wait(0.1):
            if self._closed.is_set() or revision != self._revision:
                return False
        return bool(approved and approved[0] and revision == self._revision)

    def _show_payload_preview(self, payload: str, mode: Disclosure) -> bool:
        dialog = tk.Toplevel(self.root, name="groq_preview")
        dialog.title("Groq · Anteprima del payload")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)
        message = (
            f"{mode} · Questo JSON sarà inviato ad api.groq.com. "
            "Autorizza l'invio solo per dati approvati e con un'organizzazione sul piano Free."
        )
        if mode is Disclosure.SAMPLE:
            message += " Un campione pseudonimizzato può conservare relazioni identificabili."
        ttk.Label(frame, text=message, wraplength=670).pack(fill=tk.X, pady=(0, 8))
        body = ttk.Frame(frame)
        body.pack(fill=tk.BOTH, expand=True)
        text = tk.Text(body, name="payload", width=89, height=28, wrap=tk.CHAR)
        scroll = ttk.Scrollbar(body, orient=tk.VERTICAL, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        text.insert("1.0", payload)
        text.configure(state=tk.DISABLED)
        approved = False

        def send() -> None:
            nonlocal approved
            approved = True
            dialog.destroy()

        def copy() -> None:
            self.root.clipboard_clear()
            self.root.clipboard_append(payload)

        buttons = ttk.Frame(frame)
        buttons.pack(fill=tk.X, pady=(8, 0))
        ttk.Button(buttons, text="Copia JSON", command=copy).pack(side=tk.LEFT)
        ttk.Button(buttons, text="Annulla", command=dialog.destroy).pack(side=tk.RIGHT)
        ttk.Button(
            buttons, name="approve", text="Piano Free · Autorizzo e invio", command=send,
        ).pack(side=tk.RIGHT, padx=6)
        dialog.bind("<Escape>", lambda _event: dialog.destroy())
        dialog.grab_set()
        text.focus_set()
        self.root.wait_window(dialog)
        return approved

    def _refresh_changed_files(self) -> bool:
        try:
            for index, profile in enumerate(self.profiles):
                if sha256_file(profile.path) != profile.sha256:
                    self._invalidate_plan()
                    self.profiles[index] = replace(
                        profile_workbook(profile.path), selected_sheet=profile.selected_sheet
                    )
                    self._refresh_sheet_picker()
            if self.attached_doc_path:
                text = load_instruction_document(self.attached_doc_path).text
                if text != self.attached_doc_text:
                    self._active_workflow = None
                    self.attached_doc_text = text
                    self._invalidate_plan()
        except (OSError, ValueError) as exc:
            self._invalidate_plan()
            messagebox.showwarning("Input non disponibile", str(exc))
            return False
        return True

    def _instruction_for_plan(self) -> str | None:
        if not self.profiles:
            messagebox.showwarning("Nessun Workbook", "Seleziona prima almeno un file Excel.")
            return None
        combined = "\n".join(
            p for p in (self.attached_doc_text, self.get_instruction_text()) if p.strip()
        )
        if not combined.strip():
            messagebox.showwarning(
                "Istruzioni Mancanti", "Scrivi le istruzioni o allega un documento PDF/DOCX/TXT/MD."
            )
            return None
        return combined.strip()

    def _accept_plan(self, plan: ExecutionPlan) -> ExecutionPlan:
        self.current_plan = plan
        self._planned_inputs = self._inputs()
        self._render_plan(plan)
        self.sub_notebook.select(self.tab_plan)
        return plan

    def preview_plan(self) -> ExecutionPlan | None:
        if self._provider() == _GROQ:
            self.request_preview()
            return None
        if not self._refresh_changed_files():
            return None
        instruction = self._instruction_for_plan()
        if instruction is None:
            return None
        mode = self.mode_var.get()
        if self._active_workflow is not None and self._provider() == _PYTHON:
            plan = rebind_workflow_to_workbooks(
                self._active_workflow, self.profiles, mode_override=mode
            )
        elif self._provider() == _OLLAMA:
            planner = plan_with_local_llm if self.legacy_llm_var.get() else plan_structured
            plan = planner(
                instruction, self.profiles, model=self.model_var.get(), mode_override=mode
            )
        else:
            key = verified_cache_key(instruction, self.profiles, mode)
            plan = load_verified_cache(key, self._cache_dir) or parse_instructions(
                instruction, self.profiles, mode_override=mode
            )
        return self._accept_plan(plan)

    def request_preview(self, execute_options: tuple[bool, bool] | None = None) -> bool:
        if self.is_busy:
            return False
        provider = self._provider()
        if provider == _PYTHON:
            return self.preview_plan() is not None
        if (
            not self._refresh_changed_files()
            or (instruction := self._instruction_for_plan()) is None
        ):
            return False
        revision, profiles = self._revision, self.profiles.copy()
        inputs, model, mode = self._inputs(), self.model_var.get(), self.mode_var.get()
        legacy = self.legacy_llm_var.get()
        disclosure = Disclosure(self.disclosure_var.get())
        authorize_sample = self.authorize_sample_var.get()
        cache_key = verified_cache_key(instruction, profiles, mode)
        cached = load_verified_cache(cache_key, self._cache_dir)
        if cached is not None:
            self._accept_plan(cached)
            return True
        self._set_busy(True, f"Preparazione riepilogo · {provider}…")

        def progress(message: str) -> None:
            self._queue.put(("copilot_activity", (revision, message)))

        def worker() -> None:
            try:
                if provider == _GROQ:
                    plan = plan_with_groq(
                        instruction, profiles, mode_override=mode, disclosure=disclosure,
                        authorize_sample=authorize_sample, progress=progress,
                        diagnostics_dir=self.workflows_dir / ".diagnostics",
                        approve_payload=lambda payload: self._request_payload_approval(
                            revision, payload, disclosure
                        ),
                    )
                elif legacy:
                    plan = plan_with_local_llm(
                        instruction, profiles, model=model, mode_override=mode
                    )
                else:
                    plan = plan_structured(
                        instruction, profiles, model=model, mode_override=mode,
                        progress=progress,
                    )
                self._queue.put(("plan_done", (revision, inputs, plan, execute_options)))
            except Exception as exc:
                self._queue.put(("copilot_error", str(exc)))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()
        return True

    def _set_busy(self, busy: bool, message: str = "") -> None:
        self.is_busy = busy
        for button in (self.btn_execute, self.btn_preview, self.btn_save_wf):
            button.configure(state=tk.DISABLED if busy else tk.NORMAL)
        if message:
            self.status_var.set(message)

    def start_execute(self, *, use_com: bool = True, overwrite: bool = False) -> bool:
        if self.is_busy or not self._refresh_changed_files():
            return False
        if self.current_plan is None or self._planned_inputs != self._inputs():
            if self._provider() != _PYTHON:
                if self._provider() == _GROQ or not self.legacy_llm_var.get():
                    self.status_var.set("Genera e controlla l'anteprima prima di eseguire.")
                    return False
                return self.request_preview((use_com, overwrite))
            if self.preview_plan() is None:
                return False
        plan = self.current_plan
        assert plan is not None
        if plan.has_blocking_ambiguities:
            self.status_var.set(
                "Esecuzione bloccata. Correggi le istruzioni o seleziona il foglio."
            )
            self.sub_notebook.select(self.tab_plan)
            return False

        self._set_busy(True, "Esecuzione operazioni e validazione indipendente in corso…")
        out_dir, revision = self.output_dir, self._revision
        profiles, mode = self.profiles.copy(), self.mode_var.get()
        model = (
            self.model_var.get() if plan.interpretation_source.startswith("local_llm:") else None
        )

        def worker() -> None:
            try:

                def run(candidate: ExecutionPlan) -> CopilotRunResult:
                    return execute_copilot_plan(
                        candidate,
                        output_dir=out_dir,
                        use_com=use_com,
                        overwrite=overwrite,
                        can_publish=lambda: revision == self._revision,
                        publish_unverified=model is None,
                    )

                result = run(plan)
                if (
                    model
                    and revision == self._revision
                    and result.validation.status == WorkbookStatus.DA_VERIFICARE
                ):
                    feedback = "\n".join(
                        check.detail for check in result.validation.checks if not check.passed
                    )
                    self._queue.put(("copilot_correcting", model))
                    candidate = plan_with_local_llm(
                        plan.raw_instruction,
                        profiles,
                        model=model,
                        mode_override=mode,
                        feedback=feedback,
                    )
                    if not candidate.has_blocking_ambiguities:
                        result = run(
                            replace(candidate, warnings=(*plan.warnings, *candidate.warnings))
                        )
                self._queue.put(("copilot_done", (revision, result)))
            except Exception as exc:
                self._queue.put(("copilot_error", str(exc)))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()
        return True

    def save_current_workflow(self, name: str, description: str = "") -> Path | None:
        if self.current_plan is None:
            plan = self.preview_plan()
            if plan is None:
                return None
        assert self.current_plan is not None
        verified = (
            self.last_result and self.last_result.validation.status == WorkbookStatus.VALIDATO
        )
        if self.current_plan.interpretation_source.startswith("structured_groq:") and not verified:
            self.status_var.set("Genera e verifica il workbook prima di salvare il workflow Groq.")
            return None
        saved_path = save_workflow(
            self.current_plan, name=name, workflows_dir=self.workflows_dir, description=description
        )
        self._refresh_saved_workflows()
        self.workflow_var.set(name)
        self._append_log(f"Workflow salvato: {saved_path.name}")
        return saved_path

    def load_workflow_by_path(self, path: Path) -> ExecutionPlan | None:
        wf = load_workflow(path)
        self.clear_attached_document()
        self.use_local_llm_var.set(False)
        self.provider_var.set(_PYTHON)
        self._active_workflow = wf
        if wf.plan.raw_instruction:
            self.instruction_text.delete("1.0", tk.END)
            self.instruction_text.insert("1.0", wf.plan.raw_instruction)
            self.instruction_text.edit_modified(False)
            self._active_workflow = wf
        if self.profiles:
            return self.preview_plan()
        self.current_plan = wf.plan
        self._render_plan(wf.plan)
        return wf.plan

    def pump_events(self) -> None:
        self.root.update_idletasks()
        self.root.update()
        self._drain_queue_once()

    # ---------- UI Dialogs & Helpers ----------

    def _choose_workbooks(self) -> None:
        chosen = filedialog.askopenfilenames(
            title="Seleziona uno o più workbook Excel",
            filetypes=[("Workbook Excel", "*.xlsx *.xlsm"), ("Tutti i file", "*.*")],
        )
        if chosen:
            merged = [*self.workbooks, *(Path(p) for p in chosen if Path(p) not in self.workbooks)]
            self.set_workbooks(merged)

    def _choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(title="Seleziona cartella output Copilot")
        if chosen:
            self.set_output_dir(Path(chosen))

    def _choose_document(self) -> None:
        chosen = filedialog.askopenfilename(
            title="Allega documento di istruzioni",
            filetypes=[
                ("Documenti Istruzioni", "*.pdf *.docx *.txt *.md *.markdown"),
                ("Tutti i file", "*.*"),
            ],
        )
        if chosen:
            self.attach_instruction_document(Path(chosen))

    def _apply_builtin_template(self) -> None:
        key = self.template_var.get()
        if key in BUILTIN_TEMPLATES:
            self.set_instruction_text(BUILTIN_TEMPLATES[key])

    def _refresh_saved_workflows(self) -> None:
        items = list_workflows(self.workflows_dir)
        self._saved_workflow_map = {m.name: m.path for m in items}
        self.combo_workflows["values"] = list(self._saved_workflow_map.keys())

    def _load_selected_workflow(self) -> None:
        name = self.workflow_var.get()
        if name in self._saved_workflow_map:
            self.load_workflow_by_path(self._saved_workflow_map[name])

    def _save_workflow_dialog(self) -> None:
        if self.current_plan is None and self.preview_plan() is None:
            return
        name = simpledialog.askstring("Salva Workflow", "Nome del workflow riutilizzabile:")
        if name:
            self.save_current_workflow(name)
            messagebox.showinfo("Workflow Salvato", f"Workflow '{name}' salvato con successo.")

    def open_output_folder(self) -> None:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(self.output_dir))  # noqa: S606

    def open_generated_file(self) -> None:
        if self.last_result and self.last_result.output_path and sys.platform == "win32":
            os.startfile(str(self.last_result.output_path))  # noqa: S606

    # ---------- Rendering & Queue ----------

    def _render_plan(self, plan: ExecutionPlan) -> None:
        for iid in self.tree_plan.get_children():
            self.tree_plan.delete(iid)
        for idx, op in enumerate(plan.operations, start=1):
            self.tree_plan.insert(
                "",
                tk.END,
                values=(
                    idx,
                    op.op.value,
                    op.description,
                    json.dumps(op.params, ensure_ascii=False),
                ),
            )

        notes: list[str] = []
        notes.append(
            f"Modalità: {plan.mode} | Lingua: {plan.language.upper()} | "
            f"Interprete: {plan.interpretation_source}"
        )
        for path, (sheet, header, _) in zip(
            plan.source_workbooks, plan.source_tables, strict=False
        ):
            notes.append(f"{path.name} · {sheet} · intestazione riga {header}")
        for amb in plan.ambiguities:
            cands = f" [Candidati: {', '.join(amb.candidates)}]" if amb.candidates else ""
            notes.append(f"[{amb.severity.value} - {amb.code}] {amb.message}{cands}")
        for unsup in plan.unsupported_requests:
            notes.append(f"[NON SUPPORTATO] {unsup}")
        for w in plan.warnings:
            notes.append(f"[AVVISO] {w}")

        self.plan_notes_text.configure(state=tk.NORMAL)
        self.plan_notes_text.delete("1.0", tk.END)
        self.plan_notes_text.insert("1.0", "\n".join(notes))
        self.plan_notes_text.configure(state=tk.DISABLED)

        self.status_var.set(
            f"Piano pronto ({len(plan.operations)} operazioni). "
            + (
                "Risolvi le ambiguità bloccanti."
                if plan.has_blocking_ambiguities
                else "Premi '2. Esegui e Genera Excel'."
            )
        )

    def _render_result(self, res: CopilotRunResult) -> None:
        self.last_result = res
        if (
            res.output_path and res.validation.status == WorkbookStatus.VALIDATO
            and uses_reviewed_report(res.plan)
        ):
            key = verified_cache_key(res.plan.raw_instruction, self.profiles, res.plan.mode)
            try:
                save_workflow(res.plan, name=key, workflows_dir=self._cache_dir)
            except OSError:
                self._append_log("Impossibile salvare il workflow verificato nella cache locale.")
        self.kpi_vars["output_file"].set(
            res.output_path.name if res.output_path else "Non pubblicato"
        )
        self.kpi_vars["filtered_rows"].set(str(res.filtered_row_count))
        self.kpi_vars["summary_rows"].set(str(len(res.summary_rows)))
        self.kpi_vars["validation"].set(res.validation.status.value)

        if res.output_path and res.output_path.exists():
            self.btn_open_file.configure(state=tk.NORMAL)
        else:
            self.btn_open_file.configure(state=tk.DISABLED)

        # Rebuild results tree columns dynamically
        for widget in self.results_container.winfo_children():
            widget.destroy()
        headers = res.summary_headers or ("Esito",)
        col_ids = tuple(f"c{i}" for i in range(len(headers)))
        headings = {
            cid: (str(h), 160 if idx == 0 else 130)
            for idx, (cid, h) in enumerate(zip(col_ids, headers, strict=True))
        }
        self.tree_results = self._create_tree(self.results_container, col_ids, headings)
        for row in res.summary_rows:
            self.tree_results.insert("", tk.END, values=tuple("" if v is None else v for v in row))

        for iid in self.tree_validation.get_children():
            self.tree_validation.delete(iid)
        for chk in res.validation.checks:
            self.tree_validation.insert(
                "",
                tk.END,
                values=(chk.name, "PASS" if chk.passed else "FAIL", chk.detail),
            )

        self.status_var.set(
            f"Completato in {res.elapsed_seconds:.2f}s — {res.validation.status.value}: "
            f"{res.validation.summary}"
        )
        self._append_log(
            f"Esecuzione Copilot: {res.validation.status.value} "
            f"(output={res.output_path}, righe={res.filtered_row_count}, "
            f"riepilogo={len(res.summary_rows)})."
        )
        for warning in res.warnings:
            self._append_log(warning)
        self.sub_notebook.select(self.tab_results)

    def _append_log(self, msg: str) -> None:
        stamp = time.strftime("%H:%M:%S")
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"[{stamp}] {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def diagnostics(self) -> str:
        sections = [self.status_var.get(), self.log_text.get("1.0", "end-1c")]
        if self.current_plan is not None:
            sections.append(self.plan_notes_text.get("1.0", "end-1c"))
            sections.extend(
                f"{op.op.value} {json.dumps(op.params, ensure_ascii=False)}"
                for op in self.current_plan.operations
            )
        if self.last_result is not None:
            sections.extend(
                f"{'PASS' if check.passed else 'FAIL'} {check.name} {check.detail}"
                for check in self.last_result.validation.checks
            )
        return "\n".join(section for section in sections if section)

    def copy_diagnostics(self) -> None:
        text = self.diagnostics()
        self.root.clipboard_clear()
        self.root.clipboard_append(text)

    def copy_groq_diagnostics(self) -> None:
        plan = self.current_plan
        if not plan or not plan.interpretation_source.startswith("structured_groq:"):
            self.status_var.set("Nessuna diagnostica Groq per il piano corrente.")
            return
        log = self.workflows_dir / ".diagnostics" / f"groq-{plan.plan_id}.json"
        try:
            saved = log.read_text(encoding="utf-8")
        except OSError:
            self.status_var.set("Il registro sanificato del piano Groq non è disponibile.")
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(saved)
        self.status_var.set("Diagnostica Groq sanificata copiata negli appunti.")

    def export_diagnostics(self) -> None:
        path = filedialog.asksaveasfilename(
            parent=self.root, defaultextension=".log",
            filetypes=[("Diagnostica ExcelGuard", "*.log")],
        )
        if path:
            try:
                Path(path).write_text(self.diagnostics(), encoding="utf-8")
            except OSError as exc:
                self.status_var.set(f"Esportazione diagnostica non riuscita: {exc}")

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is self.parent:
            self._closed.set()
        if event.widget is self.parent and self._poll_job is not None:
            try:
                self.root.after_cancel(self._poll_job)
            except tk.TclError:
                pass
            self._poll_job = None

    def _poll_queue(self) -> None:
        try:
            self._drain_queue_once()
        finally:
            if not self._closed.is_set():
                self._poll_job = self.root.after(80, self._poll_queue)

    def _drain_queue_once(self) -> None:
        while True:
            try:
                kind, payload = self._queue.get_nowait()
            except queue.Empty:
                break
            if kind == "plan_done":
                self._set_busy(False)
                revision, inputs, plan, execute_options = payload
                if revision != self._revision or inputs != self._inputs():
                    continue
                self._accept_plan(plan)
                if execute_options and not plan.has_blocking_ambiguities:
                    self.start_execute(use_com=execute_options[0], overwrite=execute_options[1])
            elif kind == "copilot_activity":
                revision, message = payload
                if revision == self._revision:
                    self.status_var.set(message)
                    self._append_log(message)
            elif kind == "groq_preview":
                revision, preview, mode, decision, approved = payload
                try:
                    if revision == self._revision:
                        self.status_var.set("Controlla il JSON prima di autorizzare Groq.")
                        approved.append(self._show_payload_preview(preview, mode))
                finally:
                    decision.set()
            elif kind == "copilot_correcting":
                self.status_var.set(
                    f"Correzione locale con {payload} dopo la verifica dell'output…"
                )
            elif kind == "copilot_done":
                self._set_busy(False)
                revision, result = payload
                if revision == self._revision:
                    self._accept_plan(result.plan)
                    self._render_result(result)
            elif kind == "copilot_error":
                self._set_busy(False)
                self.status_var.set(f"Errore Copilot: {payload}")
                self._append_log(f"ERRORE Copilot: {payload}")
                messagebox.showerror("Errore Copilot", str(payload))
