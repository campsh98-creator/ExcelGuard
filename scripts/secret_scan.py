"""Offline secret and local-path hygiene scanner for Git-tracked files and history."""

from __future__ import annotations

import argparse
import re
import subprocess
from pathlib import Path

SECRET_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    ("PRIVATE_KEY", re.compile(r"-----BEGIN (?:RSA |EC |DSA |OPENSSH )?PRIVATE KEY-----")),
    ("AWS_ACCESS_KEY", re.compile(r"\bAKIA[0-9A-Z]{16}\b")),
    ("GITHUB_TOKEN", re.compile(r"\b(?:ghp|gho|ghu|ghs|ghr)_[A-Za-z0-9]{20,}\b")),
    ("GITHUB_PAT", re.compile(r"\bgithub_pat_[A-Za-z0-9_]{20,}\b")),
    ("GROQ_API_KEY", re.compile(r"\bgsk_[A-Za-z0-9]{20,}\b")),
    ("OPENAI_OR_ANTHROPIC_KEY", re.compile(r"\bsk-(?:ant-)?[A-Za-z0-9_-]{20,}\b")),
    ("SLACK_TOKEN", re.compile(r"\bxox[baprs]-[A-Za-z0-9-]{10,}\b")),
    ("GOOGLE_API_KEY", re.compile(r"\bAIza[0-9A-Za-z_-]{35}\b")),
    (
        "GENERIC_SECRET_ASSIGNMENT",
        re.compile(
            r"(?i)(?:api_key|secret_key|access_token|password)\s*[:=]\s*[\"'][^\"']{8,}[\"']"
        ),
    ),
    (
        "LOCAL_USER_PROFILE_PATH",
        re.compile(
            r"(?i)(?:[A-Z]:\\"
            + "Users"
            + r"\\|/"
            + "Users"
            + r"/)[^\\\s/\"']+"
        ),
    ),
]


def _run_git(repo_root: Path, args: list[str]) -> str:
    res = subprocess.run(
        ["git", *args],
        cwd=repo_root,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
    )
    return res.stdout


def scan_repository(repo_root: Path, forbidden_words: list[str] | None = None) -> list[str]:
    findings: list[str] = []
    extra_patterns: list[tuple[str, re.Pattern[str]]] = []
    for word in forbidden_words or []:
        cleaned = word.strip()
        if cleaned:
            extra_patterns.append(
                (f"FORBIDDEN_TERM:{cleaned}", re.compile(re.escape(cleaned), re.IGNORECASE))
            )

    all_patterns = SECRET_PATTERNS + extra_patterns

    # 1. Scan all currently tracked files
    tracked = _run_git(repo_root, ["ls-files"]).splitlines()
    for rel in tracked:
        fpath = repo_root / rel
        if not fpath.is_file():
            continue
        if fpath.suffix.lower() in {".xlsx", ".xlsm", ".png", ".jpg", ".ico", ".exe", ".dll"}:
            continue
        text = fpath.read_text(encoding="utf-8", errors="replace")
        for line_no, line in enumerate(text.splitlines(), start=1):
            for label, pat in all_patterns:
                if pat.search(line):
                    findings.append(f"[TRACKED] {rel}:{line_no} -> {label}")

    # 2. Scan Git commit history
    history = _run_git(repo_root, ["log", "-p", "--all", "--no-color"])
    current_commit = "unknown"
    for line in history.splitlines():
        if line.startswith("commit "):
            current_commit = line.split(" ", 1)[1][:12]
            continue
        if not line.startswith("+") or line.startswith("+++"):
            continue
        for label, pat in all_patterns:
            if pat.search(line):
                findings.append(f"[HISTORY:{current_commit}] {label}")

    return findings


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="ExcelGuard secret & hygiene scanner")
    parser.add_argument(
        "--forbidden-words",
        nargs="*",
        default=[],
        help="Optional case-insensitive confidential terms to verify are absent.",
    )
    args = parser.parse_args(argv)

    repo_root = Path(__file__).resolve().parent.parent
    findings = scan_repository(repo_root, forbidden_words=args.forbidden_words)
    if findings:
        print(f"SECRET_SCAN_FAILED: {len(findings)} findings:")
        for item in findings:
            print("  -", item)
        return 1
    print("SECRET_SCAN_OK: 0 findings across tracked files and git history.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
