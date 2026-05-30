"""Apply core CUMT thesis formatting styles through Microsoft Word COM."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from common import backup_document, ensure_dir, ensure_docx_input, write_report


WD_ALIGN_CENTER = 1
WD_ALIGN_LEFT = 0
WD_LINE_SPACE_SINGLE = 0
WD_LINE_SPACE_EXACTLY = 4


def paragraph_text(paragraph) -> str:
    return paragraph.Range.Text.replace("\r", "").replace("\x07", "").strip()


def set_paragraph_font(paragraph, name: str, size: float, bold: bool | None = None) -> None:
    paragraph.Range.Font.Name = name
    paragraph.Range.Font.NameFarEast = name
    paragraph.Range.Font.Size = size
    if bold is not None:
        paragraph.Range.Font.Bold = -1 if bold else 0


def set_fixed_line(paragraph, points: float = 20.0) -> None:
    paragraph.Format.LineSpacingRule = WD_LINE_SPACE_EXACTLY
    paragraph.Format.LineSpacing = points


def is_heading_text(text: str) -> int:
    if re.match(r"^\d+\s+.+", text):
        return 1
    if re.match(r"^\d+\.\d+\s+.+", text):
        return 2
    if re.match(r"^\d+\.\d+\.\d+\s+.+", text):
        return 3
    return 0


def apply_styles(doc: Path, out_dir: Path) -> tuple[Path, list[str]]:
    import win32com.client  # type: ignore

    backup = backup_document(doc, out_dir)
    output = out_dir / f"{doc.stem}_styled.docx"
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    changes = [
        f"Actual input path: `{doc.resolve()}`",
        f"Backup created: `{backup.resolve()}`",
    ]
    try:
        document = word.Documents.Open(str(doc.resolve()))
        for paragraph in document.Paragraphs:
            text = paragraph_text(paragraph)
            if not text:
                continue
            level = is_heading_text(text)
            if level == 1:
                is_english = text.isascii()
                set_paragraph_font(paragraph, "Times New Roman" if is_english else "黑体", 18, True)
                paragraph.Alignment = WD_ALIGN_CENTER
                paragraph.Format.LineSpacingRule = WD_LINE_SPACE_SINGLE
                paragraph.Format.SpaceBefore = 9 if not is_english else 0
                paragraph.Format.SpaceAfter = 0 if not is_english else 9
            elif level == 2:
                is_english = text.isascii()
                set_paragraph_font(paragraph, "Times New Roman" if is_english else "黑体", 15, True)
                set_fixed_line(paragraph)
                paragraph.Format.SpaceBefore = 9
                paragraph.Format.SpaceAfter = 9
            elif level == 3:
                set_paragraph_font(paragraph, "黑体", 14, True)
                set_fixed_line(paragraph)
                paragraph.Format.SpaceBefore = 9
                paragraph.Format.SpaceAfter = 9
            elif text.startswith("图 ") or text.startswith("Figure "):
                set_paragraph_font(paragraph, "Times New Roman" if text.startswith("Figure ") else "宋体", 10.5, False)
                paragraph.Alignment = WD_ALIGN_CENTER
                paragraph.Format.LineSpacingRule = WD_LINE_SPACE_SINGLE
            elif text.startswith("表 ") or text.startswith("Table "):
                set_paragraph_font(paragraph, "Times New Roman" if text.startswith("Table ") else "宋体", 10.5, False)
                paragraph.Alignment = WD_ALIGN_CENTER
                paragraph.Format.LineSpacingRule = WD_LINE_SPACE_SINGLE
            else:
                set_paragraph_font(paragraph, "Times New Roman" if text.isascii() else "宋体", 12, False)
                paragraph.Alignment = WD_ALIGN_LEFT
                set_fixed_line(paragraph)
        document.SaveAs2(str(output.resolve()), FileFormat=16)
        changes.append(f"Styled document written: `{output.resolve()}`")
        return output, changes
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
    parser.add_argument("--out", default="output")
    args = parser.parse_args()

    doc = Path(args.doc)
    out_dir = ensure_dir(Path(args.out))
    report = out_dir / "change_report.md"
    if not ensure_docx_input(doc, report, "apply CUMT styles"):
        return 2

    try:
        _, changes = apply_styles(doc, out_dir)
    except Exception as exc:  # pragma: no cover - environment dependent
        write_report(report, ["# Change Report", "", f"- Actual input path: `{doc.resolve()}`", f"- FAIL: style application failed: {exc}"])
        return 3

    write_report(report, ["# Change Report", ""] + [f"- {c}" for c in changes])
    return 0


if __name__ == "__main__":
    sys.exit(main())
