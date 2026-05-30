"""Preflight checks for CUMT thesis Word automation.

This script creates a backup, checks Microsoft Word COM, and verifies the
document can be opened read-only. It does not modify the source document.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from common import backup_document, ensure_dir, is_legacy_doc, supported_word_extension, write_report


def check_word_com() -> tuple[bool, str]:
    try:
        import win32com.client  # type: ignore

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        version = word.Version
        word.Quit()
        return True, f"Microsoft Word COM available. Version: {version}"
    except Exception as exc:  # pragma: no cover - environment dependent
        return False, f"Microsoft Word COM unavailable: {exc}"


def can_open_readonly(doc: Path) -> tuple[bool, str]:
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    try:
        document = word.Documents.Open(str(doc.resolve()), ReadOnly=True)
        paragraph_count = document.Paragraphs.Count
        table_count = document.Tables.Count
        return True, f"Opened read-only. Paragraphs: {paragraph_count}; Tables: {table_count}"
    except Exception as exc:  # pragma: no cover - environment dependent
        return False, f"Could not open read-only through Word COM: {exc}"
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        word.Quit()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Target .doc/.docx thesis file")
    parser.add_argument("--out", default="reports", help="Output report directory")
    args = parser.parse_args()

    doc = Path(args.doc)
    out_dir = ensure_dir(Path(args.out))
    report = out_dir / "preflight_report.md"
    lines = ["# Preflight Report", ""]

    if not doc.exists():
        lines += [f"- FAIL: document not found: `{doc}`"]
        write_report(report, lines)
        return 2

    if not supported_word_extension(doc):
        lines += [f"- FAIL: unsupported extension `{doc.suffix}`. Expected .doc or .docx."]
        write_report(report, lines)
        return 2

    doc = doc.resolve()
    lines += [f"- Actual input path: `{doc}`"]
    if is_legacy_doc(doc):
        lines += [
            "- WARN: this is a legacy .doc file.",
            "- DOCX-first rule: complex edits must not run on .doc.",
            "- Next step after preflight: run `scripts/convert_doc_to_docx.py` and continue only on the generated .docx.",
        ]

    backup = backup_document(doc, out_dir)
    lines += [f"- Backup created: `{backup.resolve()}`"]

    com_ok, com_msg = check_word_com()
    lines += [f"- {'PASS' if com_ok else 'FAIL'}: {com_msg}"]
    if not com_ok:
        lines += ["", "Stop: Word COM is required. Do not continue with mutation scripts."]
        write_report(report, lines)
        return 3

    try:
        open_ok, open_msg = can_open_readonly(doc)
    except Exception as exc:  # pragma: no cover - environment dependent
        open_ok, open_msg = False, f"Could not open read-only through Word COM: {exc}"
    lines += [f"- {'PASS' if open_ok else 'FAIL'}: {open_msg}"]
    if not open_ok:
        lines += ["", "Stop: document could not be safely opened read-only."]
        write_report(report, lines)
        return 4

    lines += ["", "Result: preflight passed."]
    if is_legacy_doc(doc):
        lines += ["Do not mutate this .doc directly. Convert it to .docx first."]
    write_report(report, lines)
    return 0


if __name__ == "__main__":
    sys.exit(main())
