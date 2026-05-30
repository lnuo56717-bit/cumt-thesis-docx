"""Safely convert a legacy Word .doc thesis file to .docx with Word COM.

This script never overwrites the source .doc and never uses LibreOffice.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from common import backup_document, ensure_dir, is_docx, is_legacy_doc, supported_word_extension, timestamp, write_report


WD_FORMAT_XML_DOCUMENT = 16


def unique_working_path(source: Path, output_dir: Path) -> Path:
    candidate = output_dir / f"{source.stem}_working.docx"
    if not candidate.exists():
        return candidate
    return output_dir / f"{source.stem}_working_{timestamp()}.docx"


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


def verify_docx_readable(docx_path: Path) -> tuple[bool, str]:
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    try:
        document = word.Documents.Open(str(docx_path.resolve()), ReadOnly=True)
        paragraph_count = document.Paragraphs.Count
        table_count = document.Tables.Count
        return True, f"Verified readable .docx. Paragraphs: {paragraph_count}; Tables: {table_count}"
    except Exception as exc:  # pragma: no cover - environment dependent
        return False, f"Converted .docx could not be reopened: {exc}"
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        word.Quit()


def convert_with_word_com(source: Path, output: Path) -> None:
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    try:
        document = word.Documents.Open(str(source.resolve()), ReadOnly=False)
        document.SaveAs2(str(output.resolve()), FileFormat=WD_FORMAT_XML_DOCUMENT)
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        word.Quit()


def main() -> int:
    parser = argparse.ArgumentParser(description="Convert legacy .doc to .docx using Microsoft Word COM SaveAs2.")
    parser.add_argument("doc", help="Target .doc or .docx file")
    parser.add_argument("--out", default=None, help="Directory for the generated working .docx; default: source directory")
    parser.add_argument("--report-dir", default="reports", help="Directory for convert_report.md and preflight_report.md")
    args = parser.parse_args()

    source = Path(args.doc)
    report_dir = ensure_dir(Path(args.report_dir))
    convert_report = report_dir / "convert_report.md"
    preflight_report = report_dir / "preflight_report.md"
    lines = ["# Convert Report", ""]

    if not source.exists():
        lines += [f"- FAIL: input file not found: `{source}`"]
        write_report(convert_report, lines)
        return 2

    source = source.resolve()
    lines += [f"- Input file: `{source}`"]

    if not supported_word_extension(source):
        lines += [f"- FAIL: unsupported extension `{source.suffix}`. Expected .doc or .docx."]
        write_report(convert_report, lines)
        return 2

    if is_docx(source):
        lines += [
            "- Result: already .docx; no conversion needed.",
            f"- Working file: `{source}`",
        ]
        write_report(convert_report, lines)
        return 0

    if not is_legacy_doc(source):
        lines += [f"- FAIL: unsupported Word file type: `{source.suffix}`"]
        write_report(convert_report, lines)
        return 2

    com_ok, com_msg = check_word_com()
    lines += [f"- {'PASS' if com_ok else 'FAIL'}: {com_msg}"]
    if not com_ok:
        preflight_lines = [
            "# Preflight Report",
            "",
            f"- Input file: `{source}`",
            f"- FAIL: {com_msg}",
            "- Stop: Microsoft Word COM is required for safe .doc to .docx conversion.",
            "- No conversion was attempted.",
        ]
        lines += [
            "- Stop: Word COM is unavailable.",
            "- No conversion was attempted.",
        ]
        write_report(preflight_report, preflight_lines)
        write_report(convert_report, lines)
        return 3

    backup = backup_document(source, report_dir, "original_doc")
    lines += [f"- Backup created: `{backup.resolve()}`"]

    output_dir = ensure_dir(Path(args.out).resolve() if args.out else source.parent)
    output = unique_working_path(source, output_dir)
    lines += [f"- Output file planned: `{output.resolve()}`"]

    try:
        convert_with_word_com(source, output)
    except Exception as exc:  # pragma: no cover - environment dependent
        lines += [
            f"- FAIL: Word SaveAs2 conversion failed: {exc}",
            "- Original .doc was not overwritten.",
        ]
        write_report(
            preflight_report,
            [
                "# Preflight Report",
                "",
                f"- Input file: `{source}`",
                "- PASS: Word COM was available before conversion.",
                f"- FAIL: SaveAs2 conversion failed: {exc}",
            ],
        )
        write_report(convert_report, lines)
        return 4

    if not output.exists():
        lines += ["- FAIL: conversion reported no exception, but output file was not found."]
        write_report(convert_report, lines)
        return 5

    verify_ok, verify_msg = verify_docx_readable(output)
    lines += [f"- {'PASS' if verify_ok else 'FAIL'}: {verify_msg}"]
    if not verify_ok:
        lines += ["- Manual review required before using the converted file."]
        write_report(convert_report, lines)
        return 6

    lines += [
        "",
        "## Result",
        f"- Converted working document: `{output.resolve()}`",
        "- Use this .docx as the only file for later editing.",
        "- Keep the original .doc as an untouched backup/source record.",
    ]
    write_report(convert_report, lines)
    return 0


if __name__ == "__main__":
    sys.exit(main())
