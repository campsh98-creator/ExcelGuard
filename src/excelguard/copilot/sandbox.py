"""Isolated subprocess sandbox and AST safety checks for AI-generated Excel scripts."""

from __future__ import annotations

import ast
import os
import shutil
import stat
import subprocess
import sys
import tempfile
import textwrap
import time
from dataclasses import dataclass
from pathlib import Path

ALLOWED_IMPORTS: frozenset[str] = frozenset(
    {
        "openpyxl",
        "math",
        "statistics",
        "datetime",
        "decimal",
        "collections",
        "itertools",
        "functools",
        "re",
        "string",
        "csv",
        "json",
        "copy",
        "unicodedata",
        "operator",
        "pathlib",
        "typing",
        "dataclasses",
        "calendar",
        "fractions",
        "excelguard",
        "excel_mcp",
    }
)

BLOCKED_CALLS: frozenset[str] = frozenset(
    {
        "eval",
        "exec",
        "compile",
        "__import__",
        "open",
        "input",
        "breakpoint",
        "globals",
        "locals",
        "vars",
        "exit",
        "quit",
    }
)

BLOCKED_DUNDERS: frozenset[str] = frozenset(
    {
        "__subclasses__",
        "__globals__",
        "__builtins__",
        "__class__",
        "__bases__",
        "__mro__",
        "__code__",
        "__closure__",
        "__dict__",
        "__import__",
        "__loader__",
        "__spec__",
        "__reduce__",
        "__reduce_ex__",
        "__getattribute__",
    }
)

_BLOCKED_ATTR_METHODS: frozenset[str] = frozenset(
    {
        "write_text",
        "write_bytes",
        "unlink",
        "rmdir",
        "mkdir",
        "rename",
        "replace",
        "chmod",
        "symlink_to",
        "hardlink_to",
    }
)


@dataclass(frozen=True)
class SandboxExecution:
    succeeded: bool
    output_path: Path | None
    stdout: str
    stderr: str
    elapsed_seconds: float
    timed_out: bool = False
    safety_violations: tuple[str, ...] = ()
    staging_dir: Path | None = None

    def cleanup(self) -> None:
        if self.staging_dir and self.staging_dir.exists():
            for path in self.staging_dir.rglob("*"):
                try:
                    os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
                except OSError:
                    pass
            shutil.rmtree(self.staging_dir, ignore_errors=True)


def check_code_safety(code: str) -> list[str]:
    """Validate generated Python code with AST before any execution."""
    if not code or not code.strip():
        return ["Il codice Python generato è vuoto."]
    try:
        tree = ast.parse(code, mode="exec")
    except SyntaxError as exc:
        return [f"Errore di sintassi alla riga {exc.lineno}: {exc.msg}"]

    violations: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                top = alias.name.split(".")[0]
                if top not in ALLOWED_IMPORTS:
                    violations.append(f"Import non consentito: {alias.name}")
        elif isinstance(node, ast.ImportFrom):
            if node.level != 0 or not node.module:
                violations.append("Import relativo non consentito.")
                continue
            top = node.module.split(".")[0]
            if top not in ALLOWED_IMPORTS:
                violations.append(f"Import non consentito: {node.module}")
        elif isinstance(node, ast.Attribute):
            if node.attr in BLOCKED_DUNDERS:
                violations.append(f"Attributo non consentito: {node.attr}")
            elif node.attr in _BLOCKED_ATTR_METHODS:
                violations.append(f"Operazione filesystem diretta non consentita: .{node.attr}()")
        elif isinstance(node, ast.Name):
            if node.id in BLOCKED_DUNDERS:
                violations.append(f"Identificatore non consentito: {node.id}")
        elif isinstance(node, ast.Call):
            if isinstance(node.func, ast.Name):
                if node.func.id in BLOCKED_CALLS:
                    violations.append(f"Funzione non consentita: {node.func.id}()")
                elif node.func.id == "getattr" and len(node.args) >= 2:
                    arg = node.args[1]
                    if isinstance(arg, ast.Constant) and isinstance(arg.value, str):
                        if arg.value.startswith("__"):
                            violations.append(f"Accesso getattr non consentito: {arg.value}")
    return list(dict.fromkeys(violations))


def _minimal_env() -> dict[str, str]:
    env: dict[str, str] = {
        "PYTHONIOENCODING": "utf-8",
        "PYTHONUTF8": "1",
        "PYTHONDONTWRITEBYTECODE": "1",
    }
    for key in ("SYSTEMROOT", "COMSPEC", "WINDIR", "TEMP", "TMP", "PATH"):
        val = os.environ.get(key)
        if val:
            env[key] = val
    return env


def _build_runner_source(src_dir: Path, input_names: list[str], mode: str) -> str:
    return textwrap.dedent(
        f"""\
        import sys
        import traceback
        from pathlib import Path

        SRC_DIR = Path({str(src_dir)!r})
        if str(SRC_DIR) not in sys.path:
            sys.path.insert(0, str(SRC_DIR))

        STAGING_DIR = Path(__file__).resolve().parent
        INPUTS_DIR = STAGING_DIR / "inputs"
        OUTPUT_PATH = (STAGING_DIR / "output.xlsx").resolve()
        INPUT_PATHS = [(INPUTS_DIR / name).resolve() for name in {input_names!r}]
        MODE = {mode!r}

        import openpyxl
        from excelguard.copilot import script_helpers as eg

        _orig_load = openpyxl.load_workbook
        _orig_save = openpyxl.Workbook.save

        def _inside_staging(target: Path) -> bool:
            resolved = target.resolve()
            return resolved == STAGING_DIR.resolve() or STAGING_DIR.resolve() in resolved.parents

        def _guarded_load(filename, *args, **kwargs):
            if isinstance(filename, (str, Path)):
                if not _inside_staging(Path(filename)):
                    raise PermissionError("Lettura file consentita solo dentro la sandbox.")
            return _orig_load(filename, *args, **kwargs)

        def _guarded_save(self, filename, *args, **kwargs):
            if isinstance(filename, (str, Path)):
                if Path(filename).resolve() != OUTPUT_PATH:
                    raise PermissionError("Scrittura file consentita solo su OUTPUT_PATH.")
            return _orig_save(self, filename, *args, **kwargs)

        openpyxl.load_workbook = _guarded_load
        openpyxl.Workbook.save = _guarded_save

        script_path = STAGING_DIR / "_user_script.py"
        code = script_path.read_text(encoding="utf-8")
        namespace = {{
            "__name__": "__main__",
            "INPUT_PATHS": INPUT_PATHS,
            "OUTPUT_PATH": OUTPUT_PATH,
            "MODE": MODE,
            "openpyxl": openpyxl,
            "eg": eg,
            "Path": Path,
        }}
        try:
            compiled = compile(code, "_user_script.py", "exec")
            exec(compiled, namespace)
        except Exception:
            traceback.print_exc()
            sys.exit(1)
        """
    )


def execute_in_sandbox(
    code: str,
    input_paths: list[Path],
    mode: str,
    *,
    timeout_seconds: float = 30.0,
    staging_parent: Path | None = None,
) -> SandboxExecution:
    """Validate and execute generated Python code in an isolated staging subprocess."""
    violations = check_code_safety(code)
    if violations:
        return SandboxExecution(
            succeeded=False,
            output_path=None,
            stdout="",
            stderr="\n".join(violations),
            elapsed_seconds=0.0,
            safety_violations=tuple(violations),
        )

    parent = staging_parent
    if parent is not None:
        parent.mkdir(parents=True, exist_ok=True)
    staging = Path(tempfile.mkdtemp(prefix="excelguard_sbx_", dir=parent))
    inputs_dir = staging / "inputs"
    inputs_dir.mkdir(parents=True, exist_ok=True)

    staged_names: list[str] = []
    for idx, src in enumerate(input_paths, start=1):
        ext = src.suffix or ".xlsx"
        staged_name = f"input_{idx}{ext}"
        dst = inputs_dir / staged_name
        shutil.copy2(src, dst)
        try:
            os.chmod(dst, stat.S_IREAD)
        except OSError:
            pass
        staged_names.append(staged_name)

    script_file = staging / "_user_script.py"
    script_file.write_text(code, encoding="utf-8")

    src_dir = Path(__file__).resolve().parents[2]
    runner_file = staging / "_runner.py"
    runner_file.write_text(_build_runner_source(src_dir, staged_names, mode), encoding="utf-8")

    started = time.perf_counter()
    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        proc = subprocess.run(
            [sys.executable, "-I", str(runner_file)],
            cwd=str(staging),
            env=_minimal_env(),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_seconds,
            creationflags=creation_flags,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        elapsed = time.perf_counter() - started
        out_txt = exc.stdout if isinstance(exc.stdout, str) else ""
        err_txt = exc.stderr if isinstance(exc.stderr, str) else ""
        return SandboxExecution(
            succeeded=False,
            output_path=None,
            stdout=out_txt,
            stderr=f"Timeout esecuzione script dopo {timeout_seconds:.0f}s.\n{err_txt}".strip(),
            elapsed_seconds=elapsed,
            timed_out=True,
            staging_dir=staging,
        )

    elapsed = time.perf_counter() - started
    out_file = staging / "output.xlsx"
    ok = proc.returncode == 0 and out_file.is_file() and out_file.stat().st_size > 0
    stderr = proc.stderr or ""
    if proc.returncode == 0 and not ok:
        stderr = (stderr + "\nLo script è terminato senza salvare OUTPUT_PATH.").strip()

    return SandboxExecution(
        succeeded=ok,
        output_path=out_file if ok else None,
        stdout=proc.stdout or "",
        stderr=stderr,
        elapsed_seconds=elapsed,
        staging_dir=staging,
    )
