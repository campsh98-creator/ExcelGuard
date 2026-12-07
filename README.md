<div align="center">

# ExcelGuard

**ExcelGuard — Your AI-Powered, Local-First Spreadsheet Studio.**

A CAMPSH project for auditing, repairing, and transforming Excel workbooks from a Windows desktop workspace.

[Download v0.7.0 RC1](https://github.com/campsh98-creator/ExcelGuard/releases/tag/v0.7.0-rc1) · [Get started](#get-started) · [Benchmarks](#verified-benchmarks) · [MIT License](LICENSE)

</div>

![CAMPSH ExcelGuard v0.7.0 RC1 product mockup showing the actual dark PySide6 workspace, a synthetic orders workbook, and live Excel formulas in the preview](docs/screenshots/excelguard-studio.png)

ExcelGuard pairs a conversational assistant with a deterministic workbook repair engine. Ask for a report or use the repair workspace to inspect formulas and apply supported fixes. Preview the workbook before opening it in Excel. The repair pipeline hashes the source, makes changes in a temporary copy, and independently checks the result before export.

## What you can do

| Workspace | Capabilities |
| --- | --- |
| **AI Assistant** | Attach one or more workbooks. Give instructions in English or Italian or attach a PDF, DOCX, TXT, or Markdown brief. Review the result and continue with a follow-up. |
| **Spreadsheet preview** | Switch between input and output, browse sheets, search cells, and toggle between displayed values and Excel formulas. |
| **Audit and repair** | Find missing formulas, broken references, inconsistent data, and unsupported structures. Apply supported fixes or review ambiguous findings manually. |
| **Reusable workflows** | Save verified assistant instructions and reuse them locally on compatible workbooks. The assistant can also replay eligible verified runs from its local cache. |
| **Local-first processing** | Workbook analysis, deterministic repair, and generated-script execution run locally. Ollama can provide local inference. External providers require approval of the previewed request. |

## Desktop screenshots

The captures use the real PySide6 widgets, synthetic workbooks, and a staged example conversation. The repair capture shows results from a local audit. UI labels follow the shipping Italian interface.

| Studio Light | Audit and repair |
| --- | --- |
| [![ExcelGuard Studio Light with a synthetic orders workbook and formula preview](docs/screenshots/workspace-light.png)](docs/screenshots/workspace-light.png) | [![ExcelGuard repair workspace reporting a missing formula and a broken reference in a synthetic invoice workbook](docs/screenshots/repair-audit.png)](docs/screenshots/repair-audit.png) |

[Open the full dark workspace capture](docs/screenshots/workspace-dark.png)

## Get started

Use **Windows 10 or 11** and **Python 3.11+**. The desktop app, workbook preview, and local audit run without an AI account. Microsoft Excel is optional and separately licensed. Install it if you need native recalculation or COM-backed repair for complex workbooks.

Run these commands in PowerShell.

~~~powershell
git clone --branch v0.7.0-rc1 https://github.com/campsh98-creator/ExcelGuard.git
Set-Location ExcelGuard
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install ".[ui]"
.\.venv\Scripts\excelguard-modern.exe
~~~

### Try a local audit

Generate synthetic examples, then open the **Riparazione** workspace or run a read-only audit from PowerShell.

~~~powershell
.\.venv\Scripts\python.exe examples\generate_examples.py
.\.venv\Scripts\excelguard.exe analyze examples\workbooks --rules examples\rules_example.json
~~~

### Try the assistant with a local model

Install Ollama, then run `ollama pull gpt-oss:20b` if your machine can run that model. Open **Assistente AI**, select **Offline · Ollama**, choose an installed model, and attach a workbook. Try **Summarize orders by region and keep the totals as Excel formulas.** Review the result and its validation status before saving.

Codex CLI and compatible online providers are optional. The `online` extra installs the additional online dependencies. Provider access, limits, and terms are managed separately. [Privacy and AI](docs/PRIVACY_AND_AI.md)

## Architecture

~~~text
PySide6 desktop · Tkinter desktop · CLI
  Repair path     → OOXML + openpyxl analysis → explicit correction plan
                  → isolated copy → openpyxl or Microsoft Excel COM
                  → independent validation → atomic export and reports
  Assistant path  → workbook profiling → local or approved remote inference
                  → restricted Python subprocess → workbook and result checks
                  → preview and export
~~~

- **Desktop:** `excelguard.ui` owns the PySide6 workspaces and Qt workers.
- **Repair:** `pipeline`, `analyzer`, `planner`, and `validator` handle deterministic processing. Independent OOXML and read-only openpyxl checks verify supported edits and workbook preservation.
- **Assistant:** `excelguard.copilot` profiles input, builds the provider request, and runs generated scripts with import and operation restrictions and execution timeouts. Review the approved payload. Depending on the applicable disclosure and verification step, numeric values, dates, and formulas can appear in the request.

Legacy `.xls`, `.xlsb`, and encrypted workbooks require conversion before processing. With no Excel recalculation, formula repairs can require follow-up verification. [Compatibility matrix](docs/COMPATIBILITY_MATRIX.md)

## Verified benchmarks

Measured on Windows 11 with an Intel Core Ultra 5 225U, Python 3.13.18, and openpyxl 3.1.5. Each workload used one warm-up and seven timed runs. Workbooks were synthetic and generated before timing. These measurements cover the local engine with Excel COM and AI providers disabled.

| Workload | Median | Range |
| --- | ---: | ---: |
| Audit 1,000 order rows | 232.8 ms | 200.1–289.6 ms |
| Copy and validate 1,000 order rows | 307.9 ms | 273.3–327.0 ms |
| Audit 10,000 order rows | 2,334.1 ms | 2,098.0–2,556.4 ms |
| Copy and validate 10,000 order rows | 2,429.2 ms | 2,159.6–4,729.9 ms |
| Restore and check a missing formula in 100 invoice rows | 91.3 ms | 76.0–121.3 ms |

The benchmark verifies byte-identical copies, source immutability, and the repaired formula. Without Excel COM, the repair returns `DA_VERIFICARE` (needs verification) because the formula still needs recalculation.

Reproduce from the release checkout.

~~~powershell
.\.venv\Scripts\python.exe scripts\benchmark_repair.py
~~~

## License

ExcelGuard is free and open source under MIT. This release publishes the Python source. Dependencies retain their upstream licenses. [MIT License](LICENSE) · [Third-party notices](NOTICE.md)
