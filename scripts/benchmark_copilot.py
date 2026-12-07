"""Compare Copilot architectures using the same workbook and independently fixed answers."""

from __future__ import annotations

import argparse
import json
import re
import sqlite3
import time
from contextlib import closing
from pathlib import Path

import openpyxl
from copilot_benchmark_data import TASKS, build_workbook, compare
from openpyxl.styles import Font

from excelguard.copilot import local_llm
from excelguard.copilot.engine import execute_copilot_plan
from excelguard.copilot.parser import parse_instructions
from excelguard.copilot.profiler import parse_date_value, profile_workbook, read_sheet_table

MODEL = "gpt-oss:20b"
SQL_SCHEMA = {
    "type": "object",
    "required": ["sheets"],
    "properties": {
        "sheets": {
            "type": "array",
            "items": {
                "type": "object",
                "required": ["name", "query"],
                "properties": {"name": {"type": "string"}, "query": {"type": "string"}},
            },
        }
    },
}


def quote(identifier):
    return '"' + identifier.replace('"', '""') + '"'


def sqlite_candidate(connection, profiles, source, instruction, target, request):
    catalog = {}
    native_cells = {}
    for sheet in profiles[0].sheets:
        _, _, columns, rows = read_sheet_table(source, sheet.name, sheet.header_row)
        if not columns:
            continue
        # Preserve native date cells when a detail query returns the original columns.
        dates = [column for column in columns if "date" in column.casefold()]
        extra_columns = [f"{column} ISO" for column in dates]
        fields = ["_source_row", *columns, *extra_columns]
        connection.execute(
            f"CREATE TABLE {quote(sheet.name)} ({', '.join(quote(x) for x in fields)})"
        )
        for index, row in enumerate(rows, start=1):
            normalized = [parse_date_value(row[column]) for column in dates]
            cells = []
            for column in columns:
                value = row[column]
                if hasattr(value, "isoformat"):
                    token = value.isoformat()
                    native_cells[token] = value
                    value = token
                cells.append(value)
            extra = [value.isoformat() if value else None for value in normalized]
            connection.execute(
                f"INSERT INTO {quote(sheet.name)} VALUES ({','.join('?' for _ in fields)})",
                [index, *cells, *extra],
            )
        catalog[sheet.name] = fields
    connection.commit()
    connection.execute("PRAGMA query_only=ON")
    connection.setlimit(sqlite3.SQLITE_LIMIT_SQL_LENGTH, 12000)
    connection.setlimit(sqlite3.SQLITE_LIMIT_LENGTH, 2_000_000)
    functions = {
        "avg",
        "cast",
        "coalesce",
        "count",
        "ifnull",
        "lower",
        "max",
        "min",
        "nullif",
        "printf",
        "round",
        "strftime",
        "substr",
        "sum",
        "trim",
        "upper",
    }

    def authorize(action, first, second, database, _origin):
        if action in (sqlite3.SQLITE_SELECT, sqlite3.SQLITE_RECURSIVE):
            return sqlite3.SQLITE_OK
        if action == sqlite3.SQLITE_READ and first in catalog and database in ("main", None):
            return sqlite3.SQLITE_OK
        if action == sqlite3.SQLITE_FUNCTION and second in functions:
            return sqlite3.SQLITE_OK
        return sqlite3.SQLITE_DENY

    connection.set_authorizer(authorize)
    response = request(
        "Generate one SQLite SELECT per output sheet with the requested names and column "
        "aliases. Use ONLY authorized tables and columns. Preserve _source_row order for "
        "details unless asked to sort. Columns ending in ISO have chronological ISO dates "
        "or NULL for invalid or missing values. Use the original column to distinguish "
        "explicit missing tokens from invalid text. Use CTE or VALUES for empty months. "
        "Every query must produce rows, with headers supplied as SQLite column aliases.",
        {"schema": catalog, "instruction": instruction},
        SQL_SCHEMA,
    )
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    for item in response["sheets"]:
        deadline = time.monotonic() + 2
        connection.set_progress_handler(lambda end=deadline: int(time.monotonic() > end), 1000)
        cursor = connection.execute(item["query"])
        if not cursor.description:
            raise ValueError("No report returned.")
        sheet = workbook.create_sheet(item["name"])
        sheet.append([entry[0] for entry in cursor.description])
        rows = cursor.fetchmany(10001)
        if len(rows) > 10000:
            raise ValueError("Report row limit exceeded.")
        for row in rows:
            sheet.append([native_cells.get(value, value) for value in row])
            for cell in sheet[sheet.max_row]:
                if cell.data_type == "f":
                    cell.data_type = "s"
        sheet.freeze_panes = "A2"
        for cell in sheet[1]:
            cell.font = Font(bold=True)
            if cell.data_type == "f":
                cell.data_type = "s"
    workbook.save(target)
    workbook.close()
    return target


def request_json(system, user, schema):
    import urllib.request

    payload = {
        "model": MODEL,
        "think": "low" if MODEL == "gpt-oss:20b" else False,
        "stream": False,
        "format": schema,
        "options": {"temperature": 0, "num_ctx": 8192, "num_predict": 3500},
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": json.dumps(user, ensure_ascii=False)},
        ],
    }
    request = urllib.request.Request(
        "http://127.0.0.1:11434/api/chat",
        json.dumps(payload).encode(),
        {"Content-Type": "application/json"},
    )
    reply = local_llm._read_json(request, 300)
    return json.loads(reply["message"]["content"])


def benchmark(root, backend, tasks, *, confirm_groq_free=False):
    import ctypes
    from ctypes import wintypes

    class ProcessMemory(ctypes.Structure):
        _fields_ = [
            ("size", wintypes.DWORD),
            ("faults", wintypes.DWORD),
            ("peak", ctypes.c_size_t),
            ("working_set", ctypes.c_size_t),
            ("rest", ctypes.c_size_t * 6),
        ]

    def peak_memory_mib():
        stats = ProcessMemory()
        stats.size = ctypes.sizeof(stats)
        memory_info = ctypes.windll.psapi.GetProcessMemoryInfo
        memory_info.argtypes = [wintypes.HANDLE, ctypes.POINTER(ProcessMemory), wintypes.DWORD]
        if not memory_info(wintypes.HANDLE(-1), ctypes.byref(stats), stats.size):
            return None
        return round(stats.peak / 1024**2, 1)

    source = root / "synthetic.xlsx"
    heldout_source = root / "synthetic-heldout.xlsx"
    root.mkdir(exist_ok=True, parents=True)
    if not source.exists():
        build_workbook(source)
    if any(task.startswith("heldout_") for task in tasks) and not heldout_source.exists():
        build_workbook(heldout_source, include_heldout=True)
    common_source = source
    original_reader = local_llm._read_json
    all_correct = True
    for index, task in enumerate(tasks):
        if backend == "groq" and index:
            time.sleep(35)  # Leave room for the Free plan's rolling token limit.
        source = heldout_source if task.startswith("heldout_") else common_source
        source_bytes = source.read_bytes()
        timings = []
        replies = []

        def measure(req, timeout, inference_times=timings, model_replies=replies):
            if not req.full_url.endswith("/api/chat"):
                return original_reader(req, timeout)
            started = time.monotonic()
            try:
                response = original_reader(req, timeout)
                model_replies.append(response.get("message", {}).get("content"))
                return response
            finally:
                inference_times.append(round(time.monotonic() - started, 2))

        local_llm._read_json = measure
        output_dir = root / backend / task
        output_dir.mkdir(parents=True, exist_ok=True)
        output = output_dir / "candidate.xlsx"
        started = time.monotonic()
        result = {"backend": backend, "task": task, "model": MODEL}
        try:
            profiles = [profile_workbook(source)]
            instruction = TASKS[task]
            if backend == "sqlite":
                with closing(sqlite3.connect(":memory:")) as connection:
                    output = sqlite_candidate(
                        connection, profiles, source, instruction, output, request_json
                    )
            else:
                planner = local_llm.plan_with_local_llm
                if backend == "structured":
                    from excelguard.copilot.structured import plan_structured

                    planner = plan_structured
                if backend == "deterministic":
                    plan = parse_instructions(instruction, profiles)
                elif backend == "groq":
                    from excelguard.copilot.groq_llm import GROQ_MODEL, plan_with_groq
                    from excelguard.copilot.privacy import Disclosure

                    result["model"] = GROQ_MODEL

                    def approve(payload, directory=output_dir):
                        if not confirm_groq_free:
                            return False
                        log = directory / "approved-payloads.jsonl"
                        with log.open("a", encoding="utf-8") as file:
                            file.write(json.dumps(json.loads(payload), ensure_ascii=False) + "\n")
                        return True

                    plan = plan_with_groq(
                        instruction, profiles, mode_override="new_workbook",
                        disclosure=Disclosure.SCHEMA, approve_payload=approve,
                    )
                else:
                    plan = planner(instruction, profiles, model=MODEL, mode_override="new_workbook")
                usage = [
                    tuple(map(int, match.groups())) for note in plan.warnings
                    if (match := re.search(r"(\d+) token input, (\d+) token output", note))
                ]
                result["token_input"] = sum(item[0] for item in usage)
                result["token_output"] = sum(item[1] for item in usage)
                result["inference_notes"] = plan.warnings
                if backend == "groq":
                    timings = [
                        float(match[1]) for note in plan.warnings
                        if (match := re.search(r"\): ([\d.]+) s,", note))
                    ]
                run = execute_copilot_plan(plan, output_dir, use_com=True, overwrite=True)
                result["app_status"] = run.validation.status.value
                result["app_evidence"] = run.validation.summary
                result["blocking"] = [item.message for item in plan.ambiguities]
                result["unsupported"] = plan.unsupported_requests
                output = run.output_path or output
            result["problems"] = compare(task, output, source, source_bytes)
        except Exception as exc:
            result["problems"] = [f"{type(exc).__name__}: {exc}"]
        finally:
            local_llm._read_json = original_reader
        result.update(
            correct=not result["problems"] and result.get("app_status", "VALIDATO") == "VALIDATO",
            seconds=round(time.monotonic() - started, 2),
            llm_calls=len(timings),
            retries=(
                sum("riprova" in note for note in plan.warnings)
                if backend in {"structured", "groq"} and "app_status" in result
                else max(0, len(timings) - 1)
            ),
            inference_seconds=timings,
            process_peak_mib=peak_memory_mib(),
        )
        all_correct &= result["correct"]
        line = json.dumps(result, ensure_ascii=True)
        print(line, flush=True)
        with (root / f"{backend}.jsonl").open("a", encoding="utf-8") as file:
            file.write(line + "\n")
        if replies:
            (output_dir / "synthetic-model-responses.json").write_text(
                json.dumps(replies, ensure_ascii=False, indent=2), encoding="utf-8"
            )
    return all_correct


if __name__ == "__main__":
    cli = argparse.ArgumentParser(description=__doc__)
    cli.add_argument(
        "backend", choices=("deterministic", "baseline", "sqlite", "structured", "groq"),
    )
    cli.add_argument("tasks", nargs="*", metavar="TASK")
    cli.add_argument("--root", type=Path, default=Path("output_test/v04/benchmark"))
    cli.add_argument("--model", default=MODEL)
    cli.add_argument("--confirm-groq-free", action="store_true")
    args = cli.parse_args()
    if invalid := set(args.tasks) - TASKS.keys():
        cli.error(f"Unknown tasks: {', '.join(sorted(invalid))}")
    if args.backend == "groq" and not args.confirm_groq_free:
        cli.error("Confirm a Groq Free account and consent to send only the synthetic fixtures.")
    MODEL = args.model
    passed = benchmark(
        args.root.resolve(), args.backend, args.tasks or TASKS,
        confirm_groq_free=args.confirm_groq_free,
    )
    raise SystemExit(0 if passed else 1)
