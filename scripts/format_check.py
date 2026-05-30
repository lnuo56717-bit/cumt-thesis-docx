"""Check common CUMT thesis .docx formatting issues through Word COM."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from common import ensure_dir, ensure_docx_input, write_report


def paragraph_text(paragraph) -> str:
    return paragraph.Range.Text.replace("\r", "").replace("\x07", "").strip()


def font_name(paragraph) -> str:
    try:
        return str(paragraph.Range.Font.Name)
    except Exception:
        return ""


def check_document(doc: Path) -> list[str]:
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    findings: list[str] = [f"- Actual input path: `{doc.resolve()}`"]
    figure_numbers: list[str] = []
    table_numbers: list[str] = []
    try:
        document = word.Documents.Open(str(doc.resolve()), ReadOnly=True)
        for idx, paragraph in enumerate(document.Paragraphs, start=1):
            text = paragraph_text(paragraph)
            if not text:
                continue
            size = float(paragraph.Range.Font.Size)
            font = font_name(paragraph)
            line_rule = paragraph.Format.LineSpacingRule
            line_spacing = float(paragraph.Format.LineSpacing)

            if text.startswith("图 "):
                figure_numbers += re.findall(r"图\s*(\d+-\d+)", text)
                if abs(size - 10.5) > 0.2 or "宋" not in font:
                    findings.append(f"- WARN Paragraph {idx}: Chinese figure caption should be SimSun 10.5 pt. Found {font} {size}.")
            elif text.startswith("Figure "):
                if abs(size - 10.5) > 0.2 or "Times" not in font:
                    findings.append(f"- WARN Paragraph {idx}: English figure caption should be Times New Roman 10.5 pt. Found {font} {size}.")
            elif text.startswith("表 "):
                table_numbers += re.findall(r"表\s*(\d+-\d+)", text)
                if abs(size - 10.5) > 0.2 or "宋" not in font:
                    findings.append(f"- WARN Paragraph {idx}: Chinese table caption should be SimSun 10.5 pt. Found {font} {size}.")
            elif text.startswith("Table "):
                if abs(size - 10.5) > 0.2 or "Times" not in font:
                    findings.append(f"- WARN Paragraph {idx}: English table caption should be Times New Roman 10.5 pt. Found {font} {size}.")
            elif re.match(r"^\d+(\.\d+){0,2}\s+", text):
                if not paragraph.Range.Font.Bold:
                    findings.append(f"- WARN Paragraph {idx}: heading is not bold.")
                if not text.isascii() and "黑" not in font:
                    findings.append(f"- WARN Paragraph {idx}: Chinese heading may not use SimHei. Found {font}.")
            elif len(text) > 20 and line_rule != 4:
                findings.append(f"- WARN Paragraph {idx}: body paragraph may not use fixed line spacing.")
            elif len(text) > 20 and abs(line_spacing - 20) > 0.5 and line_rule == 4:
                findings.append(f"- WARN Paragraph {idx}: body fixed line spacing should be 20 pt. Found {line_spacing}.")

        findings.append(f"- INFO Figures detected: {', '.join(figure_numbers) if figure_numbers else 'none'}")
        findings.append(f"- INFO Tables detected: {', '.join(table_numbers) if table_numbers else 'none'}")
        return findings
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        word.Quit()


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True)
    parser.add_argument("--out", default="reports")
    args = parser.parse_args()

    doc = Path(args.doc)
    out_dir = ensure_dir(Path(args.out))
    report = out_dir / "format_check_report.md"
    if not ensure_docx_input(doc, report, "format check"):
        return 2

    try:
        findings = check_document(doc)
    except Exception as exc:  # pragma: no cover - environment dependent
        write_report(report, ["# Format Check Report", "", f"- Actual input path: `{doc.resolve()}`", f"- FAIL: Word COM format check failed: {exc}"])
        return 3

    if len(findings) == 1:
        findings.append("- PASS: no configured issues detected.")
    write_report(report, ["# Format Check Report", ""] + findings)
    return 0


if __name__ == "__main__":
    sys.exit(main())
