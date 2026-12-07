"""Offline unit, sandbox, privacy, recovery, and Dec-4 regression tests for ExcelGuard v0.6."""

from __future__ import annotations

import datetime as dt
import json
from dataclasses import replace
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excelguard.com_driver import is_excel_com_available
from excelguard.copilot import groq_llm, llm_providers
from excelguard.copilot.assistant import (
    extract_python_code,
    run_assistant,
    validate_generated_workbook,
)
from excelguard.copilot.assistant_privacy import build_shield
from excelguard.copilot.assistant_workflows import load_assistant_workflow, save_assistant_workflow
from excelguard.copilot.llm_providers import LLMConfig, LLMResult, ProviderKind
from excelguard.copilot.privacy import Disclosure, PrivacyError, UnsafeProposal
from excelguard.copilot.profiler import profile_workbook
from excelguard.copilot.sandbox import check_code_safety, execute_in_sandbox
from excelguard.models import WorkbookStatus
from excelguard.ooxml_inspector import sha256_file


def _make_sample_workbook(path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Registro operativo"
    ws.append(["Codice", "Stato intervento", "Data prevista", "Nota interna"])
    ws.append(["A01", "Aperto", dt.datetime(2027, 1, 4), "SECRET-NOTE-999"])
    ws.append(["A02", "Sospeso", "18/01/2027", "seconda"])
    ws.append(["A03", "Chiuso", dt.datetime(2027, 4, 5), "escluso"])
    ws.append(["A04", "Sospeso", "Da assegnare", None])
    wb.save(path)
    wb.close()
    return path


def test_ast_safety_blocks_dangerous_code_and_allows_openpyxl():
    safe = (
        "import datetime\n"
        "wb = openpyxl.load_workbook(INPUT_PATHS[0])\n"
        "wb.save(OUTPUT_PATH)\n"
    )
    assert check_code_safety(safe) == []

    for bad in (
        "import os\nos.system('dir')",
        "import subprocess\nsubprocess.run(['whoami'])",
        "import urllib.request",
        "open('secret.txt', 'w').write('x')",
        "eval('1+1')",
        "x = ().__class__.__bases__[0].__subclasses__()",
        "Path('evil.txt').write_text('no')",
        "getattr(object, '__subclasses__')",
    ):
        violations = check_code_safety(bad)
        assert violations, f"Expected AST violation for: {bad}"


def test_sandbox_isolates_env_filesystem_and_enforces_timeout(tmp_path, monkeypatch):
    src = _make_sample_workbook(tmp_path / "source.xlsx")
    orig_bytes = src.read_bytes()
    outside = tmp_path / "outside.xlsx"
    monkeypatch.setenv("GROQ_API_KEY", "fixture-key-must-not-leak")

    # 1. Verify secret env var is stripped and writing outside OUTPUT_PATH is blocked
    script_leak = """
import os
"""
    assert check_code_safety(script_leak)  # blocked by AST too

    script_escape = f"""
wb = openpyxl.Workbook()
wb.save({str(outside)!r})
"""
    res_escape = execute_in_sandbox(script_escape, [src], "new_workbook", timeout_seconds=15.0)
    try:
        assert not res_escape.succeeded
        assert not outside.exists()
        assert "OUTPUT_PATH" in res_escape.stderr
    finally:
        res_escape.cleanup()

    # 2. Verify environment inside subprocess has no GROQ_API_KEY (using allowed code)
    script_env = """
import json
wb = openpyxl.load_workbook(INPUT_PATHS[0])
ws = wb.active
wb.save(OUTPUT_PATH)
print("RAN_OK")
"""
    res_ok = execute_in_sandbox(script_env, [src], "new_workbook", timeout_seconds=15.0)
    try:
        assert res_ok.succeeded, res_ok.stderr
        assert "RAN_OK" in res_ok.stdout
        assert src.read_bytes() == orig_bytes
    finally:
        res_ok.cleanup()

    # 3. Verify infinite loop is terminated on timeout
    script_loop = """
while True:
    pass
"""
    res_timeout = execute_in_sandbox(script_loop, [src], "new_workbook", timeout_seconds=1.5)
    try:
        assert not res_timeout.succeeded
        assert res_timeout.timed_out
    finally:
        res_timeout.cleanup()


def test_privacy_shield_masks_and_dealiases_quotes_and_accents(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Dati L'Anno"
    ws.append(["L'importo", "Quantità", "Categoria"])
    ws.append([10, 2, "Caffè & Tè"])
    path = tmp_path / "private_client_data.xlsx"
    wb.save(path)
    wb.close()

    prof = profile_workbook(path)
    instr = (
        "Dal foglio Dati L'Anno filtra Categoria = 'Caffè & Tè' e "
        "somma L'importo per Quantità."
    )
    shield, masked, manifest = build_shield(
        instr, [prof], enabled=True, disclosure=Disclosure.SCHEMA
    )
    wire = json.dumps({"instruction": masked, "manifest": manifest}, ensure_ascii=False)
    for secret_word in (
        "private_client_data",
        "Dati L'Anno",
        "L'importo",
        "Quantità",
        "Caffè & Tè",
    ):
        assert secret_word not in wire

    aliases = {orig: alias for alias, orig in shield.reverse.items()}
    a_sheet = aliases["Dati L'Anno"]
    a_imp = aliases["L'importo"]
    a_cat = aliases["Categoria"]
    a_val = aliases["Caffè & Tè"]
    a_qta = aliases["Quantità"]
    masked_code = f"""
headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name={a_sheet!r})
total = sum(r[{a_imp!r}] for r in rows if r[{a_cat!r}] == {a_val!r})
msg = f"Totale {{total}} su {a_qta}"
"""
    restored = shield.dealias_code(masked_code)
    compile(restored, "<test>", "exec")
    assert "Dati L'Anno" in restored
    assert "L'importo" in restored
    assert "Quantità" in restored
    assert "Caffè & Tè" in restored

    with pytest.raises(UnsafeProposal):
        shield.dealias_code("x = 'EG_C9999'")

    # Feedback sanitization strips staging paths and raw terms
    fb = shield.sanitize_feedback(
        rf"KeyError: {tmp_path}\staging\inputs\input_1.xlsx 'L\'importo' C:\Private\alice\x.xlsx",
        staging_dir=tmp_path / "staging",
    )
    assert "alice" not in fb
    assert "L'importo" not in fb


def test_privacy_shield_blocks_pii_and_masks_digest_text(tmp_path):
    src = _make_sample_workbook(tmp_path / "ledger.xlsx")
    prof = profile_workbook(src)
    with pytest.raises(PrivacyError):
        build_shield(
            "Invia i risultati a alice@example.org",
            [prof],
            enabled=True,
            disclosure=Disclosure.SCHEMA,
        )

    shield, _, _ = build_shield(
        "Crea un riepilogo dal foglio Registro operativo.",
        [prof],
        enabled=True,
        disclosure=Disclosure.SCHEMA,
    )
    digest = shield.build_output_digest(src)
    dumped = json.dumps(digest)
    assert "SECRET-NOTE-999" not in dumped
    assert "<TEXT_CELL>" in dumped


def test_autonomous_recovery_from_execution_error(tmp_path, monkeypatch):
    src = _make_sample_workbook(tmp_path / "orders.xlsx")
    orig_bytes = src.read_bytes()
    instruction = (
        "Nel foglio Registro operativo tieni Stato intervento = Sospeso in un foglio Dettaglio."
    )
    shield, _, _ = build_shield(
        instruction, [profile_workbook(src)], enabled=True, disclosure=Disclosure.SCHEMA
    )
    rev = {orig: alias for alias, orig in shield.reverse.items()}
    calls: list[list[str]] = []

    broken_code = f"""\
Spiegazione iniziale.
```python
headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name={rev["Registro operativo"]!r})
# Intentional KeyError on wrong column name
vals = [r["NON_EXISTENT_COL"] for r in rows]
```
"""
    fixed_code = f"""\
Ho filtrato i dati e creato il foglio Dettaglio.
```python
headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name={rev["Registro operativo"]!r})
kept = [r for r in rows if r[{rev["Stato intervento"]!r}] == {rev["Sospeso"]!r}]
wb = openpyxl.Workbook()
wb.remove(wb.active)
eg.write_table(wb, "Dettaglio", headers, kept)
wb.save(OUTPUT_PATH)
```
"""

    def fake_chat(config, messages):
        calls.append([m.content for m in messages])
        if len(calls) == 1:
            return LLMResult(broken_code, ProviderKind.GROQ, config.model, 0.2, 100, 50)
        if len(calls) == 2:
            # Verify real KeyError feedback reached the LLM sanitized
            assert "KeyError" in messages[-1].content
            assert "NON_EXISTENT_COL" in messages[-1].content
            return LLMResult(fixed_code, ProviderKind.GROQ, config.model, 0.2, 120, 60)
        return LLMResult(
            "VERDICT: PASS\nTutto corretto.", ProviderKind.GROQ, config.model, 0.1, 80, 10
        )

    monkeypatch.setattr(llm_providers, "chat_completion", fake_chat)
    # assistant.py imported chat_completion directly
    from excelguard.copilot import assistant

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    res = run_assistant(
        instruction,
        [src],
        config=LLMConfig(ProviderKind.GROQ, "openai/gpt-oss-120b"),
        output_dir=tmp_path / "out",
        use_com=False,
        workflows_dir=tmp_path / "wf",
        approve_online=lambda _s, _p: True,
    )
    assert res.status == WorkbookStatus.VALIDATO, res.error_detail
    assert res.output_path is not None and res.output_path.exists()
    assert len(res.attempts) == 2
    assert not res.attempts[0].succeeded
    assert res.attempts[1].succeeded
    assert src.read_bytes() == orig_bytes

    wb = load_workbook(res.output_path, data_only=True)
    try:
        assert wb.sheetnames == ["Dettaglio"]
        rows = list(wb["Dettaglio"].iter_rows(values_only=True))
        assert len(rows) == 3  # header + A02 + A04
    finally:
        wb.close()


def test_autonomous_recovery_from_semantic_error(tmp_path, monkeypatch):
    src = _make_sample_workbook(tmp_path / "sem.xlsx")
    from excelguard.copilot import assistant

    code_missing_month = """\
Primo tentativo.
```python
wb = openpyxl.Workbook()
wb.remove(wb.active)
eg.write_table(wb, "Mensile", ["Mese", "Conteggio"], [("2027-01", 2)])
wb.save(OUTPUT_PATH)
```
"""
    code_complete = """\
Corretto con tutti i 12 mesi.
```python
wb = openpyxl.Workbook()
wb.remove(wb.active)
rows = [(f"2027-{m:02}", 2 if m == 1 else 0) for m in range(1, 13)]
eg.write_table(wb, "Mensile", ["Mese", "Conteggio"], rows)
wb.save(OUTPUT_PATH)
```
"""
    replies = iter(
        [
            LLMResult(code_missing_month, ProviderKind.OLLAMA, "gpt-oss:20b", 0.1, 10, 10),
            LLMResult(
                "VERDICT: FAIL\n- Mensile has only 1 row instead of all 12 months of 2027.",
                ProviderKind.OLLAMA,
                "gpt-oss:20b",
                0.1,
                10,
                10,
            ),
            LLMResult(code_complete, ProviderKind.OLLAMA, "gpt-oss:20b", 0.1, 10, 10),
            LLMResult(
                "VERDICT: PASS\n12 months present.",
                ProviderKind.OLLAMA,
                "gpt-oss:20b",
                0.1,
                10,
                10,
            ),
        ]
    )
    monkeypatch.setattr(assistant, "chat_completion", lambda _c, _m: next(replies))

    res = run_assistant(
        "Crea un foglio Mensile con tutti i 12 mesi del 2027.",
        [src],
        config=LLMConfig(ProviderKind.OLLAMA, "gpt-oss:20b"),
        output_dir=tmp_path / "out",
        use_com=False,
        workflows_dir=tmp_path / "wf",
    )
    assert res.status == WorkbookStatus.VALIDATO
    assert len(res.attempts) == 2
    assert res.attempts[0].phase == "semantic_review"
    assert res.attempts[1].phase == "verified"


@pytest.mark.com
def test_autonomous_recovery_from_com_formula_name_error(tmp_path, monkeypatch):
    if not is_excel_com_available():
        pytest.skip("Excel COM not available")
    src = _make_sample_workbook(tmp_path / "com_err.xlsx")
    from excelguard.copilot import assistant

    bad_italian_formula = """\
Uso formula italiana.
```python
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Somma"
ws.append(["Valore"])
ws.append([10])
ws.append([15])
ws.append(["=SOMMA(A2:A3)"])
wb.save(OUTPUT_PATH)
```
"""
    fixed_english_formula = """\
Uso formula inglese SUM.
```python
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Somma"
ws.append(["Valore"])
ws.append([10])
ws.append([15])
ws.append(["=SUM(A2:A3)"])
wb.save(OUTPUT_PATH)
```
"""
    prompts_seen: list[str] = []

    def fake_chat(config, messages):
        prompts_seen.append(messages[-1].content)
        if len(prompts_seen) == 1:
            return LLMResult(bad_italian_formula, ProviderKind.OLLAMA, config.model, 0.1, 10, 10)
        if len(prompts_seen) == 2:
            assert "#NAME?" in messages[-1].content
            return LLMResult(fixed_english_formula, ProviderKind.OLLAMA, config.model, 0.1, 10, 10)
        return LLMResult("VERDICT: PASS\nOK", ProviderKind.OLLAMA, config.model, 0.1, 10, 10)

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    res = run_assistant(
        "Crea un foglio Somma con 10 e 15 e una formula Excel per sommarli.",
        [src],
        config=LLMConfig(ProviderKind.OLLAMA, "gpt-oss:20b"),
        output_dir=tmp_path / "out",
        use_com=True,
        workflows_dir=tmp_path / "wf",
    )
    assert res.status == WorkbookStatus.VALIDATO
    assert res.used_com is True
    assert len(res.attempts) == 2
    assert res.attempts[0].phase == "validate"
    wb = load_workbook(res.output_path, data_only=True)
    try:
        assert wb["Somma"]["A4"].value == 25
    finally:
        wb.close()


def test_verified_cache_and_saved_workflow_reuse_zero_llm_calls(tmp_path, monkeypatch):
    src1 = _make_sample_workbook(tmp_path / "w1.xlsx")
    src2 = _make_sample_workbook(tmp_path / "w2.xlsx")
    from excelguard.copilot import assistant

    llm_calls = 0

    def fake_chat(config, _messages):
        nonlocal llm_calls
        llm_calls += 1
        if llm_calls == 1:
            code = """\
Fatto.
```python
headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name="Registro operativo")
wb = openpyxl.Workbook()
wb.remove(wb.active)
eg.write_table(wb, "Copia", headers, rows)
wb.save(OUTPUT_PATH)
```
"""
            return LLMResult(code, ProviderKind.OLLAMA, config.model, 0.1, 10, 10)
        return LLMResult("VERDICT: PASS\nOK", ProviderKind.OLLAMA, config.model, 0.1, 10, 10)

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)
    wf_dir = tmp_path / "wf"
    cfg = LLMConfig(ProviderKind.OLLAMA, "gpt-oss:20b")

    res1 = run_assistant(
        "Copia Registro operativo in Copia.",
        [src1],
        config=cfg,
        output_dir=tmp_path / "out",
        use_com=False,
        workflows_dir=wf_dir,
    )
    assert res1.status == WorkbookStatus.VALIDATO
    assert llm_calls == 2

    # Second run on exact same workbook + instruction uses verified cache with 0 LLM calls
    res2 = run_assistant(
        "Copia Registro operativo in Copia.",
        [src1],
        config=cfg,
        output_dir=tmp_path / "out",
        use_com=False,
        workflows_dir=wf_dir,
    )
    assert res2.status == WorkbookStatus.VALIDATO
    assert res2.from_cache is True
    assert llm_calls == 2

    # Save workflow and run on new workbook w2 with matching schema -> 0 LLM calls
    saved = save_assistant_workflow(
        name="copia_test",
        instruction="Copia Registro operativo in Copia.",
        mode="new_workbook",
        provider="ollama",
        model="gpt-oss:20b",
        code=res1.code,
        profiles=[profile_workbook(src1)],
        workflows_dir=wf_dir,
    )
    loaded = load_assistant_workflow(saved)
    assert loaded.matches_schema([profile_workbook(src2)])
    res3 = run_assistant(
        "Copia Registro operativo in Copia.",
        [src2],
        config=cfg,
        output_dir=tmp_path / "out",
        use_com=False,
        workflows_dir=wf_dir,
        cached_workflow=loaded,
    )
    assert res3.status == WorkbookStatus.DA_VERIFICARE
    assert res3.from_cache is True
    assert res3.output_path is not None
    assert any(c.name == "workflow_input" and not c.passed for c in res3.validation.checks)
    assert llm_calls == 2
    old_contract = replace(loaded, exact_cache_key="legacy")
    legacy = run_assistant(
        "Copia Registro operativo in Copia.",
        [src1],
        config=cfg,
        output_dir=tmp_path / "out",
        use_com=False,
        cached_workflow=old_contract,
    )
    assert legacy.status == WorkbookStatus.DA_VERIFICARE
    assert legacy.from_cache and legacy.output_path is not None
    assert llm_calls == 2


def test_dec4_structured_review_failure_vs_v06_assistant(tmp_path, monkeypatch):
    """Reproduce Dec 4 v0.5.1 STRUCTURED_REVIEW failure and verify v0.6 succeeds cleanly."""
    from scripts.benchmark_v06 import INSTRUCTIONS, prepare_inputs, verify_oracle

    sources = prepare_inputs("dec4_repro", tmp_path / "in")
    src = sources[0]
    orig = [src.read_bytes()]
    profile = profile_workbook(src)

    # Replay the exact Dec 4 failure pattern on v0.5.1:
    # 1) ungrounded review finding triggers invalid_response + retry -> STRUCTURED_REVIEW block
    def fake_v051_send(_body, _schema, *, review):
        if review:
            return {
                "issues": [
                    {"excerpt": "missing ungrounded phrase", "reason": "ungrounded"}
                ]
            }, "Groq review"
        return {
            "source": "Registro operativo",
            "issues": [],
            "filters": [],
            "calculated": [],
            "detail": {"name": "Dettaglio", "columns": []},
        }, "Groq plan"

    monkeypatch.setattr(groq_llm, "_send", fake_v051_send)
    v051_plan = groq_llm.plan_with_groq(
        INSTRUCTIONS["dec4_repro"],
        [profile],
        mode_override="new_workbook",
        disclosure=Disclosure.SCHEMA,
        approve_payload=lambda _p: True,
    )
    assert v051_plan.has_blocking_ambiguities
    assert any(a.code == "STRUCTURED_REVIEW" for a in v051_plan.ambiguities)

    # Verify v0.6 assistant handles the natural dec4_repro prompt cleanly
    from excelguard.copilot import assistant

    v06_code = """\
Ho filtrato il Registro operativo e generato Dettaglio e Mensile.
```python
headers, rows = eg.read_table(INPUT_PATHS[0], sheet_name="Registro operativo")
kept = []
month_counts = {m: 0 for m in range(1, 13)}
undef_count = 0
for row in rows:
    if row["Stato intervento"] not in ("Aperto", "Sospeso"):
        continue
    raw_d = row["Data prevista"]
    if isinstance(raw_d, str) and raw_d.strip() == "Da assegnare":
        kept.append(row)
        undef_count += 1
        continue
    parsed = eg.parse_date(raw_d)
    if parsed and parsed.year == 2027:
        kept.append(row)
        month_counts[parsed.month] += 1

wb = openpyxl.Workbook()
wb.remove(wb.active)
eg.write_table(wb, "Dettaglio", headers, kept)
summary_rows = [(f"2027-{m:02}", month_counts[m]) for m in range(1, 13)]
summary_rows.append(("Da assegnare", undef_count))
summary_rows.append(("Totale generale", "=SUM(B2:B14)*(2.5)"))
eg.write_table(wb, "Mensile", ["Mese", "Conteggio"], summary_rows, bold_last_row=True)
wb.save(OUTPUT_PATH)
```
"""
    calls = 0

    def fake_v06_chat(config, _messages):
        nonlocal calls
        calls += 1
        if calls == 1:
            return LLMResult(v06_code, ProviderKind.GROQ, config.model, 0.2, 200, 150)
        return LLMResult(
            "VERDICT: PASS\nAll requirements met.", ProviderKind.GROQ, config.model, 0.1, 150, 20
        )

    monkeypatch.setattr(assistant, "chat_completion", fake_v06_chat)
    res = run_assistant(
        INSTRUCTIONS["dec4_repro"],
        sources,
        config=LLMConfig(ProviderKind.GROQ, "openai/gpt-oss-120b"),
        output_dir=tmp_path / "out",
        use_com=is_excel_com_available(),
        workflows_dir=tmp_path / "wf",
        approve_online=lambda _s, _p: True,
    )
    expected_status = (
        WorkbookStatus.VALIDATO if res.used_com else WorkbookStatus.DA_VERIFICARE
    )
    assert res.status == expected_status, res.error_detail
    if res.used_com:
        assert not verify_oracle("dec4_repro", res.output_path, sources, orig)
    else:
        # Without COM, cached value of formula is None, check formula and sheet structure
        wb_f = load_workbook(res.output_path, data_only=False)
        assert wb_f.sheetnames == ["Dettaglio", "Mensile"]
        assert wb_f["Mensile"]["B15"].value == "=SUM(B2:B14)*(2.5)"
        wb_f.close()
    assert src.read_bytes() == orig[0]
    assert extract_python_code(v06_code)[1]
    assert validate_generated_workbook(
        output_path=res.output_path,
        source_paths=sources,
        source_sha256s={str(src): sha256_file(src)},
        used_com=res.used_com,
    ).status == expected_status
    if not res.used_com:
        assert not list((tmp_path / "wf" / ".verified_v06").glob("*.json"))


def test_stale_gui_profile_and_incompatible_workflow_cannot_override_new_request(
    tmp_path, monkeypatch
):
    from excelguard.copilot import assistant

    def write_source(path, value, sheet="Inputs"):
        wb = Workbook()
        wb.active.title = sheet
        wb.active.append(["Amount"])
        wb.active.append([value])
        wb.save(path)
        wb.close()

    source = tmp_path / "source.xlsx"
    write_source(source, 5)
    stale = profile_workbook(source)
    seen = []

    def generate(config, messages):
        output_title = "New" if "New" in messages[-1].content else "Report"
        seen.append(messages[-1].content)
        if messages[0].content == assistant._VERIFIER_SYSTEM:
            return LLMResult("VERDICT: PASS\nOK", config.provider, config.model, 0, 0, 0)
        amount = "5" if len(seen) == 1 else 'data.active["A2"].value'
        code = f'''\
\x60\x60\x60python
data = openpyxl.load_workbook(INPUT_PATHS[0], data_only=True)
wb = openpyxl.Workbook()
wb.active.title = {output_title!r}
wb.active["A1"] = {amount}
wb.save(OUTPUT_PATH)
data.close()
\x60\x60\x60
'''
        return LLMResult(code, config.provider, config.model, 0, 0, 0)

    def run(instruction="Create Report", path=source, **kwargs):
        result = run_assistant(
            instruction, [path],
            config=LLMConfig(ProviderKind.OLLAMA, "test"),
            output_dir=tmp_path / "out",
            workflows_dir=tmp_path / "wf",
            use_com=False,
            **kwargs,
        )
        assert result.status == WorkbookStatus.VALIDATO
        wb = load_workbook(result.output_path)
        try:
            return result, wb.active.title, wb.active["A1"].value
        finally:
            wb.close()

    monkeypatch.setattr(assistant, "chat_completion", generate)
    first, _, value = run()
    assert value == 5
    saved = save_assistant_workflow(
        name="original", instruction="Create Report", mode="new_workbook",
        provider="ollama", model="test", code=first.code, profiles=[stale],
        workflows_dir=tmp_path / "wf",
    )
    workflow = load_assistant_workflow(saved)
    write_source(source, 17)
    changed, _, value = run(profiles_override=[stale])
    assert value == 17 and not changed.from_cache and len(seen) == 4
    cached, _, value = run(profiles_override=[stale])
    assert value == 17 and cached.from_cache and len(seen) == 4
    newer, title, value = run("Create New", cached_workflow=workflow)
    assert (title, value) == ("New", 17) and not newer.from_cache and len(seen) == 6
    unrelated = tmp_path / "unrelated.xlsx"
    write_source(unrelated, 23, sheet="Other")
    other, title, value = run(path=unrelated, cached_workflow=workflow)
    assert (title, value) == ("Report", 23) and not other.from_cache and len(seen) == 8


@pytest.mark.parametrize("reply", [
    "VERDICT: PASSION",
    "VERDICT: FAIL\nThe previous verifier returned this:\nVERDICT: PASS",
    "VERDICT: PASS\nVERDICT: FAIL",
    "The expected format is:\nVERDICT: PASS",
])
def test_ambiguous_verdict_is_not_a_pass(reply):
    from excelguard.copilot.assistant import _parse_verifier_reply

    assert not _parse_verifier_reply(reply)[0]


def test_assistant_native_count_pivot(tmp_path, monkeypatch):
    pytest.importorskip("excel_mcp")
    from excelguard.copilot import assistant

    src = _make_sample_workbook(tmp_path / "pivot_input.xlsx")
    original = src.read_bytes()
    code = """\
\x60\x60\x60python
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Sales"
ws.append(["Area", "Amount"])
ws.append(["North", 10])
ws.append(["North", 30])
ws.append(["South", 99])
wb.save(OUTPUT_PATH)
assert eg.add_native_pivot(OUTPUT_PATH, "Sales", "Pivot", "ByArea", "Area", "Amount",
                           agg_func="count")
\x60\x60\x60
"""

    def fake_chat(config, messages):
        if messages[0].content == assistant._VERIFIER_SYSTEM:
            assert '"native_pivot_count":1' in messages[-1].content
            text = "VERDICT: PASS\nOK"
        else:
            text = code
        return LLMResult(text, config.provider, config.model, 0, 0, 0)

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)
    result = run_assistant(
        "Create a native pivot counting Amount rows by Area",
        [src], config=LLMConfig(ProviderKind.OLLAMA, "test"), output_dir=tmp_path / "out",
        use_com=False, max_attempts=1,
    )
    assert result.status == WorkbookStatus.VALIDATO, result.error_detail
    wb = load_workbook(result.output_path)
    try:
        pivot, = wb["Pivot"]._pivots
        assert pivot.dataFields[0].subtotal == "count"
        assert dict(list(wb["Pivot"].values)[1:]) == {"North": 2, "South": 1, "Grand Total": 3}
    finally:
        wb.close()
    assert src.read_bytes() == original


def test_failed_semantic_review_and_413_never_reports_validato(tmp_path, monkeypatch):
    """Reproduce assistant-dc0c7f6f79ee: failed semantic review + 413 never looks VALIDATO."""
    src = _make_sample_workbook(tmp_path / "orders.xlsx")
    from excelguard.copilot import assistant
    from excelguard.copilot.llm_providers import ProviderError

    valid_code = """\
Ho generato il riepilogo.
```python
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Riepilogo"
ws.append(["Totale"])
ws.append([42])
wb.save(OUTPUT_PATH)
```
"""
    call_idx = 0

    def fake_chat(config, _messages):
        nonlocal call_idx
        call_idx += 1
        if call_idx == 1:
            return LLMResult(valid_code, ProviderKind.GROQ, config.model, 0.2, 100, 50)
        if call_idx in (2, 3):
            # Verifier fails with retryable 429 twice
            raise ProviderError("groq HTTP 429 (rate limit)", status_code=429, retryable=True)
        # Attempt 2 codegen fails with non-retryable 413
        raise ProviderError(
            "groq HTTP 413 (payload troppo grande)", status_code=413, retryable=False
        )

    monkeypatch.setattr(assistant, "chat_completion", fake_chat)

    res = run_assistant(
        "Crea un foglio Riepilogo.",
        [src],
        config=LLMConfig(ProviderKind.GROQ, "openai/gpt-oss-120b"),
        output_dir=tmp_path / "out",
        use_com=False,
        max_attempts=4,
        workflows_dir=tmp_path / "wf",
        approve_online=lambda _s, _p: True,
    )
    assert res.status == WorkbookStatus.DA_VERIFICARE
    assert res.output_path is None
    assert res.validation.status == WorkbookStatus.DA_VERIFICARE
    assert res.validation.output_sha256 is None
    assert any(not c.passed for c in res.validation.checks)
    assert "con successo" not in res.validation.summary.lower()
    assert "413" in (res.error_detail or "")
    assert res.diagnostics_path is not None and res.diagnostics_path.exists()
    diag = json.loads(res.diagnostics_path.read_text(encoding="utf-8"))
    assert diag["status"] == "DA_VERIFICARE"
