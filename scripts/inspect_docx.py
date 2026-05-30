"""Inspect a CUMT thesis .docx document through Microsoft Word COM."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from common import ensure_dir, ensure_docx_input, write_report


TEMPLATE_RESIDUE_PATTERNS = [
    "浮选旋流分选机理研究",
    "浮选柱实验研究",
    "浮选动力学",
    "旋流场结构",
    "示例参考文献",
    "示例附录程序",
    "模板说明文字",
    "该论文有图 15 幅，表 26 个，参考文献 160 篇",
]

FRONT_MATTER_HINTS = [
    "原创性声明",
    "诚信承诺书",
    "使用授权声明",
    "AI 工具使用",
    "任务书",
    "评阅书",
]


def clean_text(text: str) -> str:
    return text.replace("\r", "").replace("\x07", "").strip()


def style_name(paragraph) -> str:
    try:
        return str(paragraph.Range.Style.NameLocal)
    except Exception:
        return ""


def inspect_with_com(doc: Path) -> dict[str, object]:
    import win32com.client  # type: ignore

    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    try:
        document = word.Documents.Open(str(doc.resolve()), ReadOnly=True)
        headings: list[tuple[int, str, str]] = []
        residues: list[tuple[int, str]] = []
        references: list[tuple[int, str]] = []
        front_matter: list[tuple[int, str]] = []
        toc_like_count = 0

        for idx, paragraph in enumerate(document.Paragraphs, start=1):
            text = clean_text(paragraph.Range.Text)
            if not text:
                continue
            style = style_name(paragraph)
            if "标题" in style or "Heading" in style or re.match(r"^\d+(\.\d+){0,2}\s+", text):
                headings.append((idx, style, text[:160]))
            if any(pattern in text for pattern in TEMPLATE_RESIDUE_PATTERNS):
                residues.append((idx, text[:200]))
            if "参考文献" in text or re.match(r"^\[\d+\]", text):
                references.append((idx, text[:160]))
            if any(hint in text for hint in FRONT_MATTER_HINTS):
                front_matter.append((idx, text[:160]))
            if re.search(r"\.{4,}\s*\d+$", text) or ("\t" in text and re.search(r"\d+$", text)):
                toc_like_count += 1

        return {
            "paragraphs": document.Paragraphs.Count,
            "tables": document.Tables.Count,
            "inline_shapes": document.InlineShapes.Count,
            "shapes": document.Shapes.Count,
            "fields": document.Fields.Count,
            "headings": headings,
            "residues": residues,
            "references": references,
            "front_matter": front_matter,
            "toc_like_count": toc_like_count,
        }
    finally:
        if document is not None:
            try:
                document.Close(False)
            except Exception:
                pass
        word.Quit()


def write_structure_report(out_dir: Path, doc: Path, data: dict[str, object]) -> None:
    lines = [
        "# Structure Check Report",
        "",
        f"- Actual input path: `{doc.resolve()}`",
        f"- Paragraphs: {data['paragraphs']}",
        f"- Tables: {data['tables']}",
        f"- Inline shapes: {data['inline_shapes']}",
        f"- Floating shapes: {data['shapes']}",
        f"- Word fields: {data['fields']}",
        f"- TOC-like entries detected: {data['toc_like_count']}",
        "",
        "## Front Matter Hints",
    ]
    front_matter = data["front_matter"]  # type: ignore[index]
    lines += [f"- Paragraph {idx}: {text}" for idx, text in front_matter] if front_matter else [
        "- WARN: no obvious front-matter markers detected."
    ]

    lines += ["", "## Headings"]
    headings = data["headings"]  # type: ignore[index]
    lines += [f"- Paragraph {idx} | {style}: {text}" for idx, style, text in headings[:300]] if headings else [
        "- WARN: no headings detected through style/number heuristics."
    ]

    lines += ["", "## Template Residue Candidates"]
    residues = data["residues"]  # type: ignore[index]
    lines += [f"- Paragraph {idx}: {text}" for idx, text in residues] if residues else [
        "- PASS: no configured template-residue phrase detected."
    ]

    lines += ["", "## Reference Placement Hints"]
    references = data["references"]  # type: ignore[index]
    lines += [f"- Paragraph {idx}: {text}" for idx, text in references[:120]] if references else [
        "- WARN: no reference markers detected."
    ]

    lines += [
        "",
        "## Manual Review",
        "- Check whether TOC entries are generated fields or static template text.",
        "- Check whether references appear after conclusion/acknowledgements instead of inside body chapters.",
        "- Check page numbering in Word UI if section breaks are complex.",
    ]
    write_report(out_dir / "structure_check_report.md", lines)


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True)
    parser.add_argument("--out", default="reports")
    args = parser.parse_args()

    doc = Path(args.doc)
    out_dir = ensure_dir(Path(args.out))
    report = out_dir / "structure_check_report.md"
    if not ensure_docx_input(doc, report, "inspect document structure"):
        return 2

    try:
        data = inspect_with_com(doc)
    except Exception as exc:  # pragma: no cover - environment dependent
        write_report(
            report,
            [
                "# Structure Check Report",
                "",
                f"- Actual input path: `{doc.resolve()}`",
                f"- FAIL: Word COM inspection failed: {exc}",
                "- Stop: do not continue with mutation scripts until preflight passes.",
            ],
        )
        return 3

    write_structure_report(out_dir, doc, data)
    return 0


if __name__ == "__main__":
    sys.exit(main())
