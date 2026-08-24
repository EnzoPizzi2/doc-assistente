from __future__ import annotations

import re
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
IGNORED_DIRS = {".git", ".venv", "venv", "__pycache__"}
TEXT_SUFFIXES = {".py", ".md", ".txt", ".json", ".yml", ".yaml", ".ps1", ".bat", ".example"}
FORBIDDEN_SUFFIXES = {".pdf", ".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".zip", ".exe", ".sqlite3", ".log"}
FORBIDDEN_NAMES = {
    ".env",
    "config.json",
    "credentials.json",
    "openai_api_key.json",
    "siccau_password.json",
    "history.sqlite3",
}
PATTERNS = {
    "caminho de usuario do Windows": re.compile(r"[A-Za-z]:\\Users\\[^\\\s]+", re.I),
    "chave OpenAI": re.compile(r"\bsk-(?:proj-)?[A-Za-z0-9_-]{16,}"),
    "token GitHub": re.compile(r"\b(?:ghp_|github_pat_)[A-Za-z0-9_]{16,}"),
    "chave privada": re.compile(r"-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----"),
}


def iter_files() -> list[Path]:
    return [
        path
        for path in ROOT.rglob("*")
        if path.is_file() and not any(part in IGNORED_DIRS for part in path.relative_to(ROOT).parts)
    ]


def main() -> int:
    problems: list[str] = []
    for path in iter_files():
        relative = path.relative_to(ROOT)
        if path.name.lower() in FORBIDDEN_NAMES:
            problems.append(f"arquivo privado: {relative}")
        if path.suffix.lower() in FORBIDDEN_SUFFIXES:
            problems.append(f"artefato binario/operacional: {relative}")
        if path.stat().st_size > 10 * 1024 * 1024:
            problems.append(f"arquivo maior que 10 MB: {relative}")
        if path.suffix.lower() not in TEXT_SUFFIXES and path.name not in {".gitignore", ".gitattributes"}:
            continue
        try:
            text = path.read_text(encoding="utf-8")
        except UnicodeDecodeError:
            problems.append(f"texto sem UTF-8: {relative}")
            continue
        for label, pattern in PATTERNS.items():
            if pattern.search(text):
                problems.append(f"{label}: {relative}")

    if problems:
        print("Auditoria publica encontrou bloqueios:")
        for problem in sorted(set(problems)):
            print(f"- {problem}")
        return 1

    print("Auditoria publica concluida sem bloqueios.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

