"""Shared helpers for the CUMT thesis Word automation scripts."""

from __future__ import annotations

import datetime as dt
import shutil
from pathlib import Path


DOCX_REQUIRED_MESSAGE = (
    "Input is a legacy .doc file. Do not run complex editing on .doc. "
    "Run scripts/convert_doc_to_docx.py first, then use the generated .docx "
    "as the only working document."
)


def timestamp() -> str:
    return dt.datetime.now().strftime("%Y%m%d_%H%M%S")


def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path


def write_report(path: Path, lines: list[str]) -> None:
    ensure_dir(path.parent)
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def supported_word_extension(path: Path) -> bool:
    return path.suffix.lower() in {".doc", ".docx"}


def is_legacy_doc(path: Path) -> bool:
    return path.suffix.lower() == ".doc"


def is_docx(path: Path) -> bool:
    return path.suffix.lower() == ".docx"


def backup_document(doc: Path, out_dir: Path, label: str = "") -> Path:
    backup_dir = ensure_dir(out_dir / "backups")
    safe_label = f"_{label}" if label else ""
    backup_path = backup_dir / f"{doc.stem}{safe_label}_{timestamp()}{doc.suffix}"
    shutil.copy2(doc, backup_path)
    return backup_path


def docx_guard_lines(doc: Path, operation: str) -> list[str]:
    return [
        f"- Operation: {operation}",
        f"- Actual input path: `{doc.resolve() if doc.exists() else doc}`",
        f"- STOP: {DOCX_REQUIRED_MESSAGE}",
        "- Next step: convert the file with `python scripts/convert_doc_to_docx.py \"<target.doc>\"`.",
    ]


def ensure_docx_input(doc: Path, report_path: Path | None = None, operation: str = "document operation") -> bool:
    """Return True only for .docx input.

    If a .doc is supplied, optionally write a stop report and return False.
    The conversion script is the only script that should accept .doc for mutation.
    """

    lines: list[str] = []
    if not doc.exists():
        lines = [
            f"- Operation: {operation}",
            f"- FAIL: document not found: `{doc}`",
        ]
    elif not supported_word_extension(doc):
        lines = [
            f"- Operation: {operation}",
            f"- FAIL: unsupported file extension `{doc.suffix}`. Expected .docx, or .doc only for conversion.",
            f"- Actual input path: `{doc.resolve()}`",
        ]
    elif is_legacy_doc(doc):
        lines = docx_guard_lines(doc, operation)
    else:
        return True

    if report_path is not None:
        write_report(report_path, lines)
    return False
