"""Simple, non-technical Tkinter workspace for the ExcelGuard v0.6 AI Excel Assistant."""

from __future__ import annotations

import os
import queue
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from typing import Any
from zipfile import BadZipFile

import openpyxl

from excelguard.copilot.assistant import AssistantRunResult, run_assistant
from excelguard.copilot.assistant_workflows import (
    AssistantWorkflow,
    list_assistant_workflows,
    load_assistant_workflow,
    save_assistant_workflow,
)
from excelguard.copilot.codex_provider import find_codex_executable, probe_codex_runtime
from excelguard.copilot.document_loader import DocumentLoadError, load_instruction_document
from excelguard.copilot.llm_providers import (
    CODEX_MODELS_FALLBACK,
    DEFAULT_CODEX_MODEL,
    DEFAULT_OLLAMA_MODEL,
    DEFAULT_ONLINE_MODEL,
    GROQ_MODELS,
    OPENAI_COMPAT_PRESETS,
    LLMConfig,
    ProviderKind,
    discover_ollama_models,
    is_external_provider,
    resolve_api_key,
    save_provider_api_key,
)
from excelguard.copilot.models import WorkbookProfile
from excelguard.copilot.privacy import Disclosure, PrivacyError
from excelguard.copilot.profiler import profile_workbook
from excelguard.models import WorkbookStatus

_PROVIDER_GROQ = "Online · Groq (Free)"
_PROVIDER_CODEX = "Locale · Codex (ChatGPT)"
_PROVIDER_OLLAMA = "Offline · Ollama"
_PROVIDER_COMPAT = "Endpoint OpenAI-compat"


class AssistantWorkspace:
    """General-purpose AI Excel Assistant tab for ExcelGuard v0.6."""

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
        self._cancel_event = threading.Event()
        self._closed = threading.Event()
        self.is_busy: bool = False
        self._run_id: int = 0

        self.workbooks: list[Path] = []
        self.profiles: list[WorkbookProfile] = []
        self.attached_doc_path: Path | None = None
        self.attached_doc_text: str = ""
        self._active_workflow: AssistantWorkflow | None = None
        self.last_result: AssistantRunResult | None = None
        self._saved_workflow_map: dict[str, Path] = {}
        self._preview_data: dict[str, tuple[list[str], list[tuple[Any, ...]]]] = {}
        self._code_visible: bool = False

        self.workbooks_var = tk.StringVar(value="Nessun file Excel caricato")
        self.schema_var = tk.StringVar(value="Struttura rilevata: —")
        self.output_dir_var = tk.StringVar(value=str(self.output_dir))
        self.mode_var = tk.StringVar(value="new_workbook")
        self.doc_var = tk.StringVar(value="Nessun documento allegato (PDF, DOCX, TXT, MD)")

        self.provider_var = tk.StringVar(value=_PROVIDER_GROQ)
        self.model_var = tk.StringVar(value=DEFAULT_ONLINE_MODEL)
        self.compat_url_var = tk.StringVar(value=OPENAI_COMPAT_PRESETS["OpenRouter (Free)"][0])
        self.disclosure_var = tk.StringVar(value=Disclosure.SCHEMA)
        self.authorize_sample_var = tk.BooleanVar(value=False)
        self.provider_status_var = tk.StringVar(value="Pronto")
        self.workflow_var = tk.StringVar(value="")
        self.preview_sheet_var = tk.StringVar(value="")
        self.status_var = tk.StringVar(
            value="Carica uno o più file Excel, scrivi cosa vuoi ottenere e premi 'Elabora con AI'."
        )

        self.kpi_vars: dict[str, tk.StringVar] = {
            "output_file": tk.StringVar(value="—"),
            "sheets": tk.StringVar(value="0"),
            "validation": tk.StringVar(value="—"),
            "mode_time": tk.StringVar(value="—"),
        }

        self._build_ui()
        self._on_provider_changed()
        self._refresh_saved_workflows()
        self._poll_job: str | None = self.root.after(80, self._poll_queue)
        self.parent.bind("<Destroy>", self._on_destroy, add="+")

    def _build_ui(self) -> None:
        # 1. File Excel & Output Card
        top_card = ttk.Frame(self.parent, style="Card.TFrame", padding=10)
        top_card.pack(fill=tk.X, pady=(0, 8))
        top_card.columnconfigure(1, weight=1)

        ttk.Label(top_card, text="File Excel:", style="Field.TLabel").grid(
            row=0, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        ttk.Label(top_card, textvariable=self.workbooks_var, style="Value.TLabel").grid(
            row=0, column=1, sticky=tk.W, pady=2
        )
        wb_btns = ttk.Frame(top_card, style="Card.TFrame")
        wb_btns.grid(row=0, column=2, sticky=tk.E, pady=2)
        ttk.Button(
            wb_btns,
            text="Aggiungi Excel...",
            command=self._choose_workbooks,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            wb_btns, text="Azzera", command=self.clear_workbooks, style="Action.TButton"
        ).pack(side=tk.LEFT)

        ttk.Label(top_card, text="Struttura:", style="Field.TLabel").grid(
            row=1, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        ttk.Label(top_card, textvariable=self.schema_var, style="Value.TLabel").grid(
            row=1, column=1, columnspan=2, sticky=tk.W, pady=2
        )

        ttk.Label(top_card, text="Output:", style="Field.TLabel").grid(
            row=2, column=0, sticky=tk.W, padx=(0, 8), pady=2
        )
        ttk.Label(top_card, textvariable=self.output_dir_var, style="Value.TLabel").grid(
            row=2, column=1, sticky=tk.W, pady=2
        )
        mode_box = ttk.Frame(top_card, style="Card.TFrame")
        mode_box.grid(row=2, column=2, sticky=tk.E, pady=2)
        ttk.Radiobutton(
            mode_box, text="Nuovo file Excel", value="new_workbook", variable=self.mode_var
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Radiobutton(
            mode_box, text="Aggiorna copia", value="transform_existing", variable=self.mode_var
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            mode_box, text="Cartella Output...", command=self._choose_output_dir,
            style="Action.TButton",
        ).pack(side=tk.LEFT)

        # 2. Prompt, Attachments, Provider & Privacy Card
        prompt_card = ttk.Frame(self.parent, style="Card.TFrame", padding=10)
        prompt_card.pack(fill=tk.X, pady=(0, 8))

        ttk.Label(
            prompt_card,
            text="Descrivi in linguaggio naturale cosa vuoi ottenere (Italiano o Inglese):",
            style="Field.TLabel",
        ).pack(anchor=tk.W)
        self.instruction_text = tk.Text(
            prompt_card, height=4, wrap=tk.WORD, font=("Segoe UI", 9), bg="#FFFFFF", fg="#0F172A"
        )
        self.instruction_text.pack(fill=tk.X, pady=(4, 6))
        self.instruction_text.bind("<<Modified>>", self._on_instruction_modified)

        doc_row = ttk.Frame(prompt_card, style="Card.TFrame")
        doc_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(
            doc_row,
            text="Allega documento (PDF/DOCX/TXT/MD)...",
            command=self._choose_document,
            style="Action.TButton",
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            doc_row, text="Rimuovi", command=self.clear_attached_document, style="Action.TButton"
        ).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(doc_row, textvariable=self.doc_var, style="Value.TLabel").pack(side=tk.LEFT)

        ai_row = ttk.Frame(prompt_card, style="Card.TFrame")
        ai_row.pack(fill=tk.X)
        ttk.Label(ai_row, text="AI:").pack(side=tk.LEFT, padx=(0, 4))
        self.combo_provider = ttk.Combobox(
            ai_row,
            textvariable=self.provider_var,
            values=(_PROVIDER_GROQ, _PROVIDER_CODEX, _PROVIDER_OLLAMA, _PROVIDER_COMPAT),
            width=22,
            state="readonly",
        )
        self.combo_provider.pack(side=tk.LEFT, padx=(0, 6))
        self.combo_provider.bind("<<ComboboxSelected>>", self._on_provider_changed)

        ttk.Label(ai_row, text="Modello:").pack(side=tk.LEFT, padx=(0, 4))
        self.combo_model = ttk.Combobox(ai_row, textvariable=self.model_var, width=23)
        self.combo_model.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(ai_row, text="Privacy:").pack(side=tk.LEFT, padx=(0, 4))
        self.combo_disclosure = ttk.Combobox(
            ai_row,
            textvariable=self.disclosure_var,
            values=tuple(d.value for d in Disclosure),
            width=22,
            state="readonly",
        )
        self.combo_disclosure.pack(side=tk.LEFT, padx=(0, 6))
        self.chk_sample = ttk.Checkbutton(
            ai_row, text="Autorizzo campione", variable=self.authorize_sample_var
        )
        self.chk_sample.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            ai_row, text="Chiave API…", command=self._configure_api_key, style="Action.TButton"
        ).pack(side=tk.LEFT, padx=(0, 4))
        self.btn_verify_provider = ttk.Button(
            ai_row,
            text="Verifica",
            command=self._on_verify_provider_clicked,
            style="Action.TButton",
        )
        self.btn_verify_provider.pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(ai_row, textvariable=self.provider_status_var, style="Value.TLabel").pack(
            side=tk.LEFT
        )

        self.compat_row = ttk.Frame(prompt_card, style="Card.TFrame")
        ttk.Label(self.compat_row, text="Endpoint URL:").pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(self.compat_row, textvariable=self.compat_url_var, width=48).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        self.preset_var = tk.StringVar(value="OpenRouter (Free)")
        preset_cb = ttk.Combobox(
            self.compat_row,
            textvariable=self.preset_var,
            values=tuple(OPENAI_COMPAT_PRESETS.keys()),
            state="readonly",
            width=26,
        )
        preset_cb.pack(side=tk.LEFT)
        preset_cb.bind("<<ComboboxSelected>>", self._apply_compat_preset)

        # 3. Action Bar
        act_bar = ttk.Frame(self.parent)
        act_bar.pack(fill=tk.X, pady=(0, 4))
        self.btn_run = ttk.Button(
            act_bar, text="Elabora con AI", command=self.start_run, style="Primary.TButton"
        )
        self.btn_run.pack(side=tk.LEFT, padx=(0, 6))
        self.btn_cancel = ttk.Button(
            act_bar,
            text="Annulla",
            command=self.cancel_run,
            style="Action.TButton",
            state=tk.DISABLED,
        )
        self.btn_cancel.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Label(act_bar, text="Workflow:", style="Sub.TLabel").pack(side=tk.LEFT, padx=(0, 4))
        self.combo_workflows = ttk.Combobox(
            act_bar, textvariable=self.workflow_var, values=[], state="readonly", width=22
        )
        self.combo_workflows.pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            act_bar, text="Carica", command=self._load_selected_workflow, style="Action.TButton"
        ).pack(side=tk.LEFT, padx=(0, 4))
        self.btn_save_wf = ttk.Button(
            act_bar,
            text="Salva workflow",
            command=self._save_workflow_dialog,
            style="Action.TButton",
            state=tk.DISABLED,
        )
        self.btn_save_wf.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_open_file = ttk.Button(
            act_bar,
            text="Apri file Excel",
            command=self.open_generated_file,
            style="Action.TButton",
            state=tk.DISABLED,
        )
        self.btn_open_file.pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(
            act_bar, text="Apri cartella", command=self.open_output_folder, style="Action.TButton"
        ).pack(side=tk.RIGHT)

        prog_row = ttk.Frame(self.parent)
        prog_row.pack(fill=tk.X, pady=(0, 6))
        self.progress = ttk.Progressbar(prog_row, orient=tk.HORIZONTAL, mode="determinate")
        self.progress.pack(fill=tk.X, pady=(0, 2))
        ttk.Label(prog_row, textvariable=self.status_var, style="Sub.TLabel").pack(anchor=tk.W)

        # 4. Two-tab Results & Details Notebook
        self.sub_notebook = ttk.Notebook(self.parent)
        self.sub_notebook.pack(fill=tk.BOTH, expand=True)

        self.tab_result = ttk.Frame(self.sub_notebook, padding=6)
        self.tab_details = ttk.Frame(self.sub_notebook, padding=6)
        self.sub_notebook.add(self.tab_result, text="Risultato")
        self.sub_notebook.add(self.tab_details, text="Verifica e Dettagli")

        # Result KPIs + Plain Summary + Sheet Preview
        kpi_strip = ttk.Frame(self.tab_result)
        kpi_strip.pack(fill=tk.X, pady=(0, 6))
        for idx, (k, title) in enumerate(
            [
                ("output_file", "FILE GENERATO"),
                ("sheets", "FOGLI"),
                ("validation", "VERIFICA"),
                ("mode_time", "MODALITÀ / TEMPO"),
            ]
        ):
            card = ttk.Frame(kpi_strip, style="Card.TFrame", padding=(8, 4))
            card.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0 if idx == 0 else 6, 0))
            ttk.Label(card, text=title, style="KPITitle.TLabel").pack(anchor=tk.W)
            ttk.Label(card, textvariable=self.kpi_vars[k], style="Field.TLabel").pack(anchor=tk.W)

        summary_box = ttk.LabelFrame(self.tab_result, text="Riepilogo elaborazione", padding=4)
        summary_box.pack(fill=tk.X, pady=(0, 6))
        self.summary_text = tk.Text(
            summary_box, height=3, wrap=tk.WORD, font=("Segoe UI", 9), bg="#FFFFFF", fg="#0F172A"
        )
        self.summary_text.pack(fill=tk.X)
        self.summary_text.configure(state=tk.DISABLED)

        preview_hdr = ttk.Frame(self.tab_result)
        preview_hdr.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(preview_hdr, text="Anteprima foglio:", style="Sub.TLabel").pack(
            side=tk.LEFT, padx=(0, 6)
        )
        self.combo_preview_sheet = ttk.Combobox(
            preview_hdr, textvariable=self.preview_sheet_var, values=[], state="readonly", width=30
        )
        self.combo_preview_sheet.pack(side=tk.LEFT)
        self.combo_preview_sheet.bind("<<ComboboxSelected>>", self._render_preview_sheet)

        self.preview_container = ttk.Frame(self.tab_result)
        self.preview_container.pack(fill=tk.BOTH, expand=True)
        self.tree_preview = self._create_tree(
            self.preview_container,
            columns=("col1", "col2", "col3"),
            headings={
                "col1": ("Colonna 1", 180),
                "col2": ("Colonna 2", 180),
                "col3": ("Colonna 3", 180),
            },
        )

        # Validation & Details Tab
        val_top = ttk.Frame(self.tab_details)
        val_top.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        self.tree_validation = self._create_tree(
            val_top,
            columns=("check", "esito", "dettaglio"),
            headings={
                "check": ("Verifica Indipendente", 210),
                "esito": ("Esito", 85),
                "dettaglio": ("Dettaglio", 680),
            },
        )

        diag_bar = ttk.Frame(self.tab_details)
        diag_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            diag_bar, text="Copia diagnostica sanificata", command=self.copy_sanitized_diagnostics
        ).pack(side=tk.LEFT, padx=(0, 6))
        self.btn_toggle_code = ttk.Button(
            diag_bar, text="Mostra codice Python", command=self._toggle_code_panel
        )
        self.btn_toggle_code.pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            diag_bar, text="Esporta diagnostica…", command=self.export_diagnostics
        ).pack(side=tk.LEFT)

        self.code_frame = ttk.LabelFrame(
            self.tab_details, text="Codice Python verificato", padding=4
        )
        self.code_text = tk.Text(
            self.code_frame,
            height=8,
            wrap=tk.NONE,
            font=("Consolas", 9),
            bg="#F8FAFC",
            fg="#0F172A",
        )
        self.code_text.pack(fill=tk.BOTH, expand=True)
        self.code_text.configure(state=tk.DISABLED)

        log_box = ttk.LabelFrame(self.tab_details, text="Log Assistente AI", padding=4)
        log_box.pack(fill=tk.BOTH, expand=True)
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

    # ---------- Provider & Config Helpers ----------

    def _provider_kind(self) -> ProviderKind:
        selected = self.provider_var.get()
        if selected == _PROVIDER_CODEX:
            return ProviderKind.CODEX
        if selected == _PROVIDER_OLLAMA:
            return ProviderKind.OLLAMA
        if selected == _PROVIDER_COMPAT:
            return ProviderKind.OPENAI_COMPAT
        return ProviderKind.GROQ

    def _build_llm_config(self) -> LLMConfig:
        kind = self._provider_kind()
        model = self.model_var.get().strip()
        if kind == ProviderKind.CODEX:
            return LLMConfig(
                provider=ProviderKind.CODEX,
                model=model or DEFAULT_CODEX_MODEL,
                timeout_seconds=120.0,
            )
        if kind == ProviderKind.OLLAMA:
            return LLMConfig(
                provider=ProviderKind.OLLAMA,
                model=model or DEFAULT_OLLAMA_MODEL,
                max_tokens=1500,
                timeout_seconds=420.0,
            )
        if kind == ProviderKind.OPENAI_COMPAT:
            return LLMConfig(
                provider=ProviderKind.OPENAI_COMPAT,
                model=model or OPENAI_COMPAT_PRESETS["OpenRouter (Free)"][1],
                base_url=self.compat_url_var.get().strip(),
                timeout_seconds=90.0,
            )
        return LLMConfig(
            provider=ProviderKind.GROQ,
            model=model or DEFAULT_ONLINE_MODEL,
            timeout_seconds=90.0,
        )

    def _on_provider_changed(self, _event: tk.Event | None = None) -> None:
        kind = self._provider_kind()
        if kind == ProviderKind.GROQ:
            self.compat_row.pack_forget()
            self.combo_model.configure(values=GROQ_MODELS, state="readonly")
            if self.model_var.get() not in GROQ_MODELS:
                self.model_var.set(DEFAULT_ONLINE_MODEL)
            self.combo_disclosure.configure(state="readonly")
            self.chk_sample.configure(state=tk.NORMAL)
        elif kind == ProviderKind.CODEX:
            self.compat_row.pack_forget()
            self.combo_model.configure(values=CODEX_MODELS_FALLBACK, state="normal")
            if self.model_var.get() not in CODEX_MODELS_FALLBACK:
                self.model_var.set(DEFAULT_CODEX_MODEL)
            self.combo_disclosure.configure(state="readonly")
            self.chk_sample.configure(state=tk.NORMAL)
        elif kind == ProviderKind.OLLAMA:
            self.compat_row.pack_forget()
            _, models, _ = discover_ollama_models(timeout=0.5)
            self.combo_model.configure(values=models, state="normal")
            if self.model_var.get() not in models:
                chosen_model = (
                    DEFAULT_OLLAMA_MODEL if DEFAULT_OLLAMA_MODEL in models else models[0]
                )
                self.model_var.set(chosen_model)
            self.combo_disclosure.configure(state=tk.DISABLED)
            self.chk_sample.configure(state=tk.DISABLED)
        else:
            self.compat_row.pack(fill=tk.X, pady=(6, 0))
            preset_models = tuple(m for _, m in OPENAI_COMPAT_PRESETS.values())
            self.combo_model.configure(values=preset_models, state="normal")
            if not self.model_var.get() or self.model_var.get() in GROQ_MODELS:
                self.model_var.set(OPENAI_COMPAT_PRESETS["OpenRouter (Free)"][1])
            self.combo_disclosure.configure(state="readonly")
            self.chk_sample.configure(state=tk.NORMAL)
        self.refresh_provider_status(probe=False)

    def _apply_compat_preset(self, _event: tk.Event | None = None) -> None:
        preset = OPENAI_COMPAT_PRESETS.get(self.preset_var.get())
        if preset:
            self.compat_url_var.set(preset[0])
            self.model_var.set(preset[1])

    def _configure_api_key(self) -> None:
        kind = self._provider_kind()
        if kind == ProviderKind.CODEX:
            messagebox.showinfo(
                "Codex (Account ChatGPT)",
                "Codex utilizza l'account ChatGPT già autenticato nel runtime locale "
                "tramite Codex CLI: non è richiesta alcuna chiave API.",
                parent=self.root,
            )
            return
        if kind == ProviderKind.OLLAMA:
            messagebox.showinfo("Ollama locale", "Ollama gira in locale e non richiede chiavi API.")
            return
        title = "Chiave Groq" if kind == ProviderKind.GROQ else "Chiave API OpenAI-compat"
        prompt = (
            "Inserisci la chiave API Groq Free (salvata in Gestione credenziali di Windows):"
            if kind == ProviderKind.GROQ
            else "Inserisci la chiave API per l'endpoint selezionato:"
        )
        value = simpledialog.askstring(title, prompt, parent=self.root, show="*")
        if value is None:
            return
        try:
            save_provider_api_key(kind, value)
        except PrivacyError as exc:
            messagebox.showerror(title, str(exc), parent=self.root)
        else:
            self.refresh_provider_status(probe=False)
            self.status_var.set("Chiave API salvata in Gestione credenziali di Windows.")

    def _on_verify_provider_clicked(self) -> None:
        kind = self._provider_kind()
        if kind not in (ProviderKind.CODEX, ProviderKind.OLLAMA):
            self.refresh_provider_status(probe=True)
            return
        self.provider_status_var.set("Verifica runtime in corso…")
        self.btn_verify_provider.configure(state=tk.DISABLED)

        def worker() -> None:
            try:
                if kind == ProviderKind.CODEX:
                    status = probe_codex_runtime(timeout=15.0)
                    models = status.models if status.ready else ()
                    detail = status.detail
                else:
                    ok, found_models, detail = discover_ollama_models(timeout=2.0)
                    models = found_models if ok else ()
                self._queue.put(("provider_probe", (kind, detail, models)))
            except Exception as exc:
                self._queue.put(("provider_probe", (kind, f"Verifica fallita: {exc}", ())))

        threading.Thread(target=worker, daemon=True).start()

    def refresh_provider_status(self, *, probe: bool = True) -> str:
        kind = self._provider_kind()
        if kind == ProviderKind.CODEX:
            if probe:
                status = probe_codex_runtime(timeout=15.0)
                if status.ready and status.models:
                    self.combo_model.configure(values=status.models)
                    if self.model_var.get() not in status.models:
                        self.model_var.set(status.models[0])
                self.provider_status_var.set(status.detail)
                self._append_log(status.detail)
                return status.detail
            exe = find_codex_executable()
            msg = (
                "Codex CLI rilevata (ChatGPT locale · premi 'Verifica' per stato)"
                if exe is not None
                else "Codex CLI non trovata"
            )
            self.provider_status_var.set(msg)
            return msg
        if kind == ProviderKind.OLLAMA:
            if probe:
                ok, models, detail = discover_ollama_models(timeout=2.0)
                if ok and models:
                    self.combo_model.configure(values=models)
                self.provider_status_var.set(detail)
                self._append_log(detail)
                return detail
            msg = "100% locale su loopback (nessun dato inviato online)"
            self.provider_status_var.set(msg)
            return msg
        cfg = self._build_llm_config()
        has_key = bool(resolve_api_key(cfg))
        msg = "Chiave API configurata" if has_key else "Configura chiave API"
        self.provider_status_var.set(msg)
        return msg

    # ---------- Programmable API ----------

    def set_workbooks(self, paths: list[Path]) -> None:
        try:
            self.profiles = [profile_workbook(Path(path)) for path in paths]
        except (
            OSError,
            ValueError,
            openpyxl.utils.exceptions.InvalidFileException,
            BadZipFile,
        ) as exc:
            self.profiles = []
            messagebox.showwarning("File Excel non valido", str(exc))
        self.workbooks = [p.path for p in self.profiles]
        if not self.profiles:
            self.workbooks_var.set("Nessun file Excel caricato")
            self.schema_var.set("Struttura rilevata: —")
            return
        if len(self.workbooks) == 1:
            self.workbooks_var.set(str(self.workbooks[0]))
        else:
            self.workbooks_var.set(
                f"{len(self.workbooks)} file: {', '.join(p.name for p in self.workbooks)}"
            )
        parts: list[str] = []
        for prof in self.profiles[:2]:
            sheets_desc = ", ".join(f"{s.name} ({s.row_count} righe)" for s in prof.sheets[:4])
            parts.append(f"{prof.path.name}: {sheets_desc}")
        self.schema_var.set(" | ".join(parts)[:130])
        self._append_log(f"Caricati {len(self.workbooks)} file Excel.")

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

    def get_instruction_text(self) -> str:
        return self.instruction_text.get("1.0", tk.END).strip()

    def attach_instruction_document(self, path: Path) -> bool:
        try:
            loaded = load_instruction_document(Path(path))
        except DocumentLoadError as exc:
            messagebox.showerror("Errore Documento", str(exc))
            return False
        self._active_workflow = None
        self.attached_doc_path = loaded.path
        self.attached_doc_text = loaded.text
        self.doc_var.set(
            f"Allegato: {loaded.path.name} ({loaded.format.upper()}, {loaded.char_count} caratteri)"
        )
        self._append_log(f"Allegato documento: {loaded.path.name}")
        return True

    def clear_attached_document(self) -> None:
        self._active_workflow = None
        self.attached_doc_path = None
        self.attached_doc_text = ""
        self.doc_var.set("Nessun documento allegato (PDF, DOCX, TXT, MD)")

    def _on_instruction_modified(self, _event: tk.Event) -> None:
        if self.instruction_text.edit_modified():
            self.instruction_text.edit_modified(False)
            if (
                self._active_workflow
                and self.get_instruction_text() != self._active_workflow.instruction.strip()
            ):
                self._active_workflow = None

    def _combined_instruction(self) -> str | None:
        if not self.profiles:
            messagebox.showwarning("Nessun file Excel", "Carica prima almeno un file Excel.")
            return None
        if self.attached_doc_path:
            try:
                self.attached_doc_text = load_instruction_document(self.attached_doc_path).text
            except DocumentLoadError as exc:
                messagebox.showerror("Documento non disponibile", str(exc))
                return None
        parts = [p for p in (self.attached_doc_text, self.get_instruction_text()) if p.strip()]
        combined = "\n\n".join(parts).strip()
        if not combined:
            messagebox.showwarning(
                "Istruzioni mancanti",
                "Scrivi cosa vuoi ottenere o allega un documento di istruzioni.",
            )
            return None
        return combined

    def _request_online_approval(self, run_id: int, summary: str, payload: str) -> bool:
        decision = threading.Event()
        approved: list[bool] = []
        self._queue.put(("online_consent", (run_id, summary, payload, decision, approved)))
        while not decision.wait(0.1):
            if self._closed.is_set() or self._cancel_event.is_set() or run_id != self._run_id:
                return False
        return bool(approved and approved[0] and run_id == self._run_id)

    def _show_online_consent(self, summary: str, payload: str) -> bool:
        dialog = tk.Toplevel(self.root, name="assistant_online_consent")
        dialog.title("Conferma invio AI online")
        dialog.transient(self.root)
        frame = ttk.Frame(dialog, padding=12)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text=summary, wraplength=640, style="Field.TLabel").pack(
            fill=tk.X, pady=(0, 8)
        )
        ttk.Label(
            frame,
            text=(
                "I file Excel restano sul tuo PC. Verrà inviata solo la richiesta "
                "pseudonimizzata (e le correzioni/verifiche automatiche necessarie "
                "all'interno di questa elaborazione)."
            ),
            wraplength=640,
        ).pack(fill=tk.X, pady=(0, 8))

        payload_box = ttk.Frame(frame)
        text = tk.Text(payload_box, name="payload", width=84, height=20, wrap=tk.CHAR)
        scroll = ttk.Scrollbar(payload_box, orient=tk.VERTICAL, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)
        text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        text.insert("1.0", payload)
        text.configure(state=tk.DISABLED)

        shown = False

        def toggle_payload() -> None:
            nonlocal shown
            shown = not shown
            if shown:
                payload_box.pack(fill=tk.BOTH, expand=True, pady=(0, 8))
                btn_toggle.configure(text="Nascondi payload sanificato")
            else:
                payload_box.pack_forget()
                btn_toggle.configure(text="Mostra payload sanificato")

        approved = False

        def approve() -> None:
            nonlocal approved
            approved = True
            dialog.destroy()

        buttons = ttk.Frame(frame)
        buttons.pack(fill=tk.X, pady=(4, 0))
        btn_toggle = ttk.Button(
            buttons, text="Mostra payload sanificato", command=toggle_payload
        )
        btn_toggle.pack(side=tk.LEFT)
        ttk.Button(buttons, text="Annulla", command=dialog.destroy).pack(side=tk.RIGHT)
        ttk.Button(
            buttons,
            name="approve",
            text="Autorizzo e invia",
            command=approve,
            style="Primary.TButton",
        ).pack(side=tk.RIGHT, padx=6)

        dialog.bind("<Escape>", lambda _e: dialog.destroy())
        dialog.grab_set()
        self.root.wait_window(dialog)
        return approved

    def start_run(self, *, use_com: bool = True, overwrite: bool = False) -> bool:
        if self.is_busy:
            return False
        instruction = self._combined_instruction()
        if instruction is None:
            return False

        cfg = self._build_llm_config()
        external = is_external_provider(cfg.provider, cfg.base_url)
        disclosure = Disclosure(self.disclosure_var.get()) if external else Disclosure.SCHEMA
        authorize_sample = bool(self.authorize_sample_var.get())

        self._run_id += 1
        run_id = self._run_id
        self._cancel_event.clear()
        self._set_busy(True, "Avvio elaborazione AI…")

        sources = list(self.workbooks)
        profiles = list(self.profiles)
        out_dir = self.output_dir
        mode = self.mode_var.get()
        wf_dir = self.workflows_dir
        reusable = (
            self._active_workflow
            if (self._active_workflow and self._active_workflow.matches_schema(profiles))
            else None
        )

        def progress(msg: str) -> None:
            self._queue.put(("progress", (run_id, msg)))

        def worker() -> None:
            try:
                res = run_assistant(
                    instruction,
                    sources,
                    config=cfg,
                    output_dir=out_dir,
                    mode=mode,
                    disclosure=disclosure,
                    authorize_sample=authorize_sample,
                    use_com=use_com,
                    overwrite=overwrite,
                    workflows_dir=wf_dir,
                    cached_workflow=reusable,
                    approve_online=(
                        (
                            lambda summary, payload: self._request_online_approval(
                                run_id, summary, payload
                            )
                        )
                        if external
                        else None
                    ),
                    progress=progress,
                    cancel_event=self._cancel_event,
                    profiles_override=profiles,
                )
                self._queue.put(("done", (run_id, res)))
            except Exception as exc:
                self._queue.put(("error", (run_id, str(exc))))

        self._worker_thread = threading.Thread(target=worker, daemon=True)
        self._worker_thread.start()
        return True

    def cancel_run(self) -> None:
        if self.is_busy:
            self._cancel_event.set()
            self.status_var.set("Annullamento richiesto…")
            self._append_log("Annullamento richiesto dall'utente.")

    def _set_busy(self, busy: bool, message: str = "") -> None:
        self.is_busy = busy
        self.btn_run.configure(state=tk.DISABLED if busy else tk.NORMAL)
        self.btn_cancel.configure(state=tk.NORMAL if busy else tk.DISABLED)
        if busy:
            self.btn_save_wf.configure(state=tk.DISABLED)
            self.btn_open_file.configure(state=tk.DISABLED)
            self.progress.configure(mode="indeterminate")
            self.progress.start(12)
        else:
            self.progress.stop()
            self.progress.configure(mode="determinate", value=100)
        if message:
            self.status_var.set(message)

    # ---------- Rendering, Preview & Workflows ----------

    def _render_result(self, res: AssistantRunResult) -> None:
        self.last_result = res
        effective_status = (
            res.status
            if res.output_path is not None
            else (
                WorkbookStatus.ERRORE
                if res.status == WorkbookStatus.ERRORE
                else WorkbookStatus.DA_VERIFICARE
            )
        )
        self.kpi_vars["output_file"].set(
            res.output_path.name if res.output_path else "Non pubblicato"
        )
        self.kpi_vars["sheets"].set(str(len(res.sheets_created)))
        self.kpi_vars["validation"].set(effective_status.value)
        mode_tag = "Cache 0 token" if res.from_cache else f"{len(res.attempts)} tent."
        self.kpi_vars["mode_time"].set(f"{mode_tag} · {res.elapsed_seconds:.1f}s")

        if res.output_path and res.output_path.exists():
            self.btn_open_file.configure(state=tk.NORMAL)
        else:
            self.btn_open_file.configure(state=tk.DISABLED)

        if effective_status == WorkbookStatus.VALIDATO and res.code:
            self.btn_save_wf.configure(state=tk.NORMAL)
        else:
            self.btn_save_wf.configure(state=tk.DISABLED)

        val_summary = res.validation.summary
        if effective_status != WorkbookStatus.VALIDATO and "con successo" in val_summary.lower():
            val_summary = "Elaborazione non completata."

        if effective_status == WorkbookStatus.VALIDATO:
            summary_msg = res.explanation or val_summary
        elif res.error_detail and res.error_detail not in val_summary:
            summary_msg = f"{val_summary}\nDettaglio: {res.error_detail}"
        else:
            summary_msg = res.error_detail or val_summary

        self.summary_text.configure(state=tk.NORMAL)
        self.summary_text.delete("1.0", tk.END)
        self.summary_text.insert("1.0", summary_msg)
        self.summary_text.configure(state=tk.DISABLED)

        self.code_text.configure(state=tk.NORMAL)
        self.code_text.delete("1.0", tk.END)
        self.code_text.insert("1.0", res.code or "# Nessun codice generato")
        self.code_text.configure(state=tk.DISABLED)

        for iid in self.tree_validation.get_children():
            self.tree_validation.delete(iid)
        for chk in res.validation.checks:
            self.tree_validation.insert(
                "",
                tk.END,
                values=(chk.name, "PASS" if chk.passed else "FAIL", chk.detail),
            )
        for att in res.attempts:
            self.tree_validation.insert(
                "",
                tk.END,
                values=(
                    f"Tentativo {att.attempt} ({att.phase})",
                    "PASS" if att.succeeded else "RETRY/FAIL",
                    att.error_summary
                    or f"Completato (LLM {att.llm_seconds:.1f}s, exec {att.exec_seconds:.2f}s)",
                ),
            )

        self._load_preview_workbook(res.output_path)
        status_detail = (
            val_summary
            if effective_status == WorkbookStatus.VALIDATO
            else (res.error_detail or val_summary)
        )
        self.status_var.set(
            f"{effective_status.value} in {res.elapsed_seconds:.2f}s — {status_detail}"
        )
        self._append_log(
            f"Run {res.run_id}: {effective_status.value} "
            f"(output={res.output_path}, fogli={len(res.sheets_created)}, "
            f"tentativi={len(res.attempts)}, "
            f"token={res.total_prompt_tokens}+{res.total_completion_tokens})."
        )
        for w in res.warnings:
            self._append_log(w)
        self.sub_notebook.select(
            self.tab_result if effective_status == WorkbookStatus.VALIDATO else self.tab_details
        )

    def _load_preview_workbook(self, output_path: Path | None) -> None:
        self._preview_data.clear()
        if output_path is None or not output_path.is_file():
            self.combo_preview_sheet.configure(values=())
            self.preview_sheet_var.set("")
            self._rebuild_preview_tree(["Esito"], [("Nessun file generato",)])
            return
        wb = openpyxl.load_workbook(output_path, data_only=True, read_only=True)
        try:
            for sname in wb.sheetnames:
                ws = wb[sname]
                rows = [tuple(r) for r in ws.iter_rows(max_row=201, values_only=True)]
                if not rows:
                    self._preview_data[sname] = (["Vuoto"], [])
                    continue
                headers = [
                    str(c) if c is not None else f"Col_{i}" for i, c in enumerate(rows[0], 1)
                ]
                body = [
                    tuple("" if v is None else v for v in r[: len(headers)])
                    for r in rows[1:]
                ]
                self._preview_data[sname] = (headers, body)
        finally:
            wb.close()
        names = list(self._preview_data.keys())
        self.combo_preview_sheet.configure(values=names)
        if names:
            self.preview_sheet_var.set(names[0])
            self._render_preview_sheet()

    def _render_preview_sheet(self, _event: tk.Event | None = None) -> None:
        sname = self.preview_sheet_var.get()
        headers, rows = self._preview_data.get(sname, (["Colonna"], []))
        self._rebuild_preview_tree(headers, rows)

    def _rebuild_preview_tree(self, headers: list[str], rows: list[tuple[Any, ...]]) -> None:
        for w in self.preview_container.winfo_children():
            w.destroy()
        safe_headers = headers[:25] or ["Valore"]
        col_ids = tuple(f"c{i}" for i in range(len(safe_headers)))
        headings = {
            cid: (str(h), 150 if idx == 0 else 120)
            for idx, (cid, h) in enumerate(zip(col_ids, safe_headers, strict=True))
        }
        self.tree_preview = self._create_tree(self.preview_container, col_ids, headings)
        for row in rows[:200]:
            vals = tuple("" if v is None else v for v in row[: len(safe_headers)])
            self.tree_preview.insert("", tk.END, values=vals)

    def _toggle_code_panel(self) -> None:
        self._code_visible = not self._code_visible
        if self._code_visible:
            self.code_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
            self.btn_toggle_code.configure(text="Nascondi codice Python")
        else:
            self.code_frame.pack_forget()
            self.btn_toggle_code.configure(text="Mostra codice Python")

    def save_current_workflow(self, name: str, description: str = "") -> Path | None:
        if not self.last_result or self.last_result.status != WorkbookStatus.VALIDATO:
            self.status_var.set("Genera e verifica un file Excel prima di salvare il workflow.")
            return None
        instruction = self.get_instruction_text() or self._combined_instruction() or ""
        saved = save_assistant_workflow(
            name=name,
            description=description,
            instruction=instruction,
            mode=self.mode_var.get(),
            provider=self.last_result.provider,
            model=self.last_result.model,
            code=self.last_result.code,
            profiles=self.profiles,
            workflows_dir=self.workflows_dir,
        )
        self._refresh_saved_workflows()
        self.workflow_var.set(name)
        self._append_log(f"Workflow AI salvato: {saved.name}")
        return saved

    def load_workflow_by_path(self, path: Path) -> AssistantWorkflow:
        wf = load_assistant_workflow(path)
        self._active_workflow = wf
        self.clear_attached_document()
        self.set_mode(wf.mode)
        self.instruction_text.delete("1.0", tk.END)
        self.instruction_text.insert("1.0", wf.instruction)
        self.instruction_text.edit_modified(False)
        self._active_workflow = wf
        self.status_var.set(f"Workflow '{wf.name}' caricato. Premi 'Elabora con AI' per eseguirlo.")
        return wf

    def _refresh_saved_workflows(self) -> None:
        items = list_assistant_workflows(self.workflows_dir)
        self._saved_workflow_map = {m.name: m.path for m in items}
        self.combo_workflows["values"] = list(self._saved_workflow_map.keys())

    def _load_selected_workflow(self) -> None:
        name = self.workflow_var.get()
        if name in self._saved_workflow_map:
            self.load_workflow_by_path(self._saved_workflow_map[name])

    def _save_workflow_dialog(self) -> None:
        if not self.last_result or self.last_result.status != WorkbookStatus.VALIDATO:
            return
        name = simpledialog.askstring("Salva Workflow AI", "Nome del workflow:", parent=self.root)
        if name:
            saved = self.save_current_workflow(name)
            if saved:
                messagebox.showinfo(
                    "Workflow salvato", f"Workflow '{name}' salvato.", parent=self.root
                )

    # ---------- File Dialogs & Diagnostics ----------

    def _choose_workbooks(self) -> None:
        chosen = filedialog.askopenfilenames(
            title="Seleziona uno o più file Excel",
            filetypes=[("Workbook Excel", "*.xlsx *.xlsm"), ("Tutti i file", "*.*")],
        )
        if chosen:
            merged = [*self.workbooks, *(Path(p) for p in chosen if Path(p) not in self.workbooks)]
            self.set_workbooks(merged)

    def _choose_output_dir(self) -> None:
        chosen = filedialog.askdirectory(title="Seleziona cartella output")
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

    def open_output_folder(self) -> None:
        self.output_dir.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(self.output_dir))  # noqa: S606

    def open_generated_file(self) -> None:
        if self.last_result and self.last_result.output_path and sys.platform == "win32":
            os.startfile(str(self.last_result.output_path))  # noqa: S606

    def _append_log(self, msg: str) -> None:
        stamp = time.strftime("%H:%M:%S")
        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, f"[{stamp}] {msg}\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def diagnostics(self) -> str:
        sections = [self.status_var.get(), self.log_text.get("1.0", "end-1c")]
        if self.last_result is not None:
            sections.extend(
                f"{'PASS' if c.passed else 'FAIL'} {c.name}: {c.detail}"
                for c in self.last_result.validation.checks
            )
            if self.last_result.error_detail:
                sections.append(f"ERRORE: {self.last_result.error_detail}")
        return "\n".join(s for s in sections if s)

    def copy_sanitized_diagnostics(self) -> None:
        if self.last_result and self.last_result.diagnostics_path:
            try:
                content = self.last_result.diagnostics_path.read_text(encoding="utf-8")
                self.root.clipboard_clear()
                self.root.clipboard_append(content)
                self.status_var.set("Diagnostica sanificata copiata negli appunti.")
                return
            except OSError:
                pass
        self.root.clipboard_clear()
        self.root.clipboard_append(self.diagnostics())
        self.status_var.set("Log diagnostico copiato negli appunti.")

    def export_diagnostics(self) -> None:
        path = filedialog.asksaveasfilename(
            parent=self.root,
            defaultextension=".log",
            filetypes=[("Diagnostica ExcelGuard", "*.log")],
        )
        if path:
            try:
                Path(path).write_text(self.diagnostics(), encoding="utf-8")
            except OSError as exc:
                self.status_var.set(f"Esportazione diagnostica non riuscita: {exc}")

    # ---------- Queue Polling ----------

    def pump_events(self) -> None:
        self.root.update_idletasks()
        self.root.update()
        self._drain_queue_once()

    def _on_destroy(self, event: tk.Event) -> None:
        if event.widget is self.parent:
            self._closed.set()
            if self._poll_job is not None:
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
            if kind == "progress":
                run_id, msg = payload
                if run_id == self._run_id:
                    self.status_var.set(msg)
                    self._append_log(msg)
            elif kind == "online_consent":
                run_id, summary, text_payload, decision, approved = payload
                try:
                    if run_id == self._run_id:
                        self.status_var.set("Conferma l'invio del payload pseudonimizzato.")
                        approved.append(self._show_online_consent(summary, text_payload))
                finally:
                    decision.set()
            elif kind == "done":
                run_id, res = payload
                if run_id == self._run_id:
                    self._set_busy(False)
                    self._render_result(res)
            elif kind == "error":
                run_id, err = payload
                if run_id == self._run_id:
                    self._set_busy(False, f"Errore: {err}")
                    self._append_log(f"ERRORE: {err}")
                    messagebox.showerror("Errore Assistente AI", str(err), parent=self.root)
            elif kind == "provider_probe":
                probed_kind, detail, models = payload
                self.btn_verify_provider.configure(state=tk.NORMAL)
                if probed_kind == self._provider_kind():
                    if models:
                        self.combo_model.configure(values=models)
                        if self.model_var.get() not in models:
                            self.model_var.set(models[0])
                    self.provider_status_var.set(detail)
                    self._append_log(detail)
