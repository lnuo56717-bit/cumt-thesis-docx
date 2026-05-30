"""Insert text, figures, or tables into a CUMT thesis .docx document."""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from common import backup_document, ensure_dir, ensure_docx_input, write_report


WD_ALIGN_CENTER = 1
WD_COLLAPSE_END = 0
WD_LINE_SPACE_SINGLE = 0
WD_LINE_SPACE_EXACTLY = 4
WD_TABLE_AUTOFIT_WINDOW = 2


def parse_request(path: Path) -> dict[str, str]:
    data: dict[str, list[str]] = {}
    current: str | None = None
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.rstrip()
        match = re.match(r"^【(.+?)】\s*$", line)
        if match:
            current = match.group(1).strip()
            data[current] = []
            continue
        if current:
            data[current].append(line)
    return {key: "\n".join(value).strip() for key, value in data.items()}


def detect_mode(req: dict[str, str]) -> str:
    if "图片文件" in req:
        return "figure"
    if "表格数据" in req:
        return "table"
    return "text"


def paragraph_text(paragraph) -> str:
    return paragraph.Range.Text.replace("\r", "").replace("\x07", "").strip()


def find_anchor(document, location: str):
    tokens = re.findall(r"\d+(?:\.\d+)*", location)
    best = None
    for paragraph in document.Paragraphs:
        text = paragraph_text(paragraph)
        if not text:
            continue
        if tokens and any(text.startswith(token) for token in reversed(tokens)):
            best = paragraph
        elif location and location in text:
            best = paragraph
    if best is None:
        return None
    rng = best.Range.Duplicate
    rng.Collapse(WD_COLLAPSE_END)
    return rng


def set_font(paragraph, font: str, size: float, bold: bool = False) -> None:
    paragraph.Range.Font.Name = font
    paragraph.Range.Font.NameFarEast = font
    paragraph.Range.Font.Size = size
    paragraph.Range.Font.Bold = -1 if bold else 0


def set_caption(paragraph, english: bool) -> None:
    set_font(paragraph, "Times New Roman" if english else "宋体", 10.5, False)
    paragraph.Alignment = WD_ALIGN_CENTER
    paragraph.Format.LineSpacingRule = WD_LINE_SPACE_SINGLE


def apply_body_format(paragraph) -> None:
    text = paragraph_text(paragraph)
    set_font(paragraph, "Times New Roman" if text.isascii() else "宋体", 12, False)
    paragraph.Format.LineSpacingRule = WD_LINE_SPACE_EXACTLY
    paragraph.Format.LineSpacing = 20
    paragraph.Format.FirstLineIndent = 24


def insert_text(anchor, req: dict[str, str]) -> list[str]:
    title = req.get("章节标题", "")
    body = req.get("正文", "")
    anchor.InsertAfter("\n" + title + "\n" + body + "\n")
    return ["Inserted section heading and body text."]


def insert_figure(document, anchor, req: dict[str, str], base_dir: Path) -> list[str]:
    image = Path(req["图片文件"])
    if not image.is_absolute():
        image = base_dir / image
    if not image.exists():
        raise FileNotFoundError(f"image not found: {image}")
    anchor.InsertParagraphAfter()
    anchor.Collapse(WD_COLLAPSE_END)
    inline_shape = document.InlineShapes.AddPicture(str(image.resolve()), False, True, anchor)
    page_width = document.PageSetup.PageWidth - document.PageSetup.LeftMargin - document.PageSetup.RightMargin
    inline_shape.LockAspectRatio = True
    inline_shape.Width = page_width * 0.8
    inline_shape.Range.ParagraphFormat.Alignment = WD_ALIGN_CENTER
    rng = inline_shape.Range.Duplicate
    rng.Collapse(WD_COLLAPSE_END)
    rng.InsertAfter("\n" + req.get("中文图题", "") + "\n" + req.get("英文图题", "") + "\n")
    return ["Inserted figure, centered image, and bilingual captions."]


def parse_markdown_table(text: str) -> list[list[str]]:
    rows: list[list[str]] = []
    for line in text.splitlines():
        if not line.strip().startswith("|"):
            continue
        cells = [cell.strip() for cell in line.strip().strip("|").split("|")]
        if all(re.fullmatch(r":?-{3,}:?", cell) for cell in cells):
            continue
        rows.append(cells)
    return rows


def insert_table(document, anchor, req: dict[str, str]) -> list[str]:
    titles = req.get("表格标题", "").splitlines()
    title_text = "\n".join(titles[:2])
    anchor.InsertAfter("\n" + title_text + "\n")
    anchor.Collapse(WD_COLLAPSE_END)
    rows = parse_markdown_table(req.get("表格数据", ""))
    if not rows:
        raise ValueError("no markdown table rows found")
    table = document.Tables.Add(anchor, len(rows), max(len(row) for row in rows))
    for r_idx, row in enumerate(rows, start=1):
        for c_idx, cell in enumerate(row, start=1):
            table.Cell(r_idx, c_idx).Range.Text = cell
    table.AutoFitBehavior(WD_TABLE_AUTOFIT_WINDOW)
    table.Rows.Alignment = WD_ALIGN_CENTER
    table.Borders.Enable = False
    table.Borders(1).LineStyle = 1
    table.Borders(3).LineStyle = 1
    table.Rows(1).Borders(3).LineStyle = 1
    table.Rows(1).Range.Font.Bold = -1
    return ["Inserted bilingual table title and markdown table."]


def normalize_inserted_format(document) -> None:
    front_matter_markers = ["原创性声明", "诚信承诺书", "使用授权声明", "任务书", "评阅书"]
    for paragraph in document.Paragraphs:
        text = paragraph_text(paragraph)
        if not text:
            continue
        if text.startswith("图 ") or text.startswith("表 "):
            set_caption(paragraph, english=False)
        elif text.startswith("Figure ") or text.startswith("Table "):
            set_caption(paragraph, english=True)
        elif re.match(r"^\d+\.\d+\.\d+\s+", text):
            set_font(paragraph, "黑体", 14, True)
            paragraph.Format.LineSpacingRule = WD_LINE_SPACE_EXACTLY
            paragraph.Format.LineSpacing = 20
            paragraph.Format.SpaceBefore = 9
            paragraph.Format.SpaceAfter = 9
        elif re.match(r"^\d+\.\d+\s+", text):
            set_font(paragraph, "Times New Roman" if text.isascii() else "黑体", 15, True)
            paragraph.Format.LineSpacingRule = WD_LINE_SPACE_EXACTLY
            paragraph.Format.LineSpacing = 20
            paragraph.Format.SpaceBefore = 9
            paragraph.Format.SpaceAfter = 9
        elif not any(marker in text for marker in front_matter_markers):
            apply_body_format(paragraph)


def save_inserted(doc: Path, request: Path, out_dir: Path) -> tuple[Path, list[str]]:
    import win32com.client  # type: ignore

    req = parse_request(request)
    mode = detect_mode(req)
    backup = backup_document(doc, out_dir)
    output = out_dir / f"{doc.stem}_edited.docx"
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    document = None
    changes = [
        f"Actual input path: `{doc.resolve()}`",
        f"Backup created: `{backup.resolve()}`",
        f"Mode: {mode}",
    ]
    try:
        document = word.Documents.Open(str(doc.resolve()))
        anchor = find_anchor(document, req.get("插入位置", ""))
        if anchor is None:
            raise RuntimeError("could not locate insertion anchor; no content was inserted")
        if mode == "figure":
            changes += insert_figure(document, anchor, req, request.parent)
        elif mode == "table":
            changes += insert_table(document, anchor, req)
        else:
            changes += insert_text(anchor, req)
        normalize_inserted_format(document)
        document.SaveAs2(str(output.resolve()), FileFormat=16)
        changes.append(f"Output written: `{output.resolve()}`")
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
    parser.add_argument("--request", required=True)
    parser.add_argument("--out", default="output")
    args = parser.parse_args()

    doc = Path(args.doc)
    request = Path(args.request)
    out_dir = ensure_dir(Path(args.out))
    report = out_dir / "change_report.md"
    if not ensure_docx_input(doc, report, "insert thesis content"):
        write_report(out_dir / "manual_fix_list.md", ["# Manual Fix List", "", "- Convert the .doc source to .docx before insertion."])
        return 2
    if not request.exists():
        write_report(report, ["# Change Report", "", f"- Actual input path: `{doc.resolve()}`", f"- FAIL: request file not found: `{request}`"])
        return 2

    try:
        _, changes = save_inserted(doc, request, out_dir)
    except Exception as exc:  # pragma: no cover - environment dependent
        write_report(report, ["# Change Report", "", f"- Actual input path: `{doc.resolve()}`", f"- FAIL: insertion failed: {exc}"])
        write_report(out_dir / "manual_fix_list.md", ["# Manual Fix List", "", f"- Review insertion request manually: {exc}"])
        return 3

    write_report(report, ["# Change Report", ""] + [f"- {c}" for c in changes])
    write_report(
        out_dir / "manual_fix_list.md",
        [
            "# Manual Fix List",
            "",
            "- Update TOC fields in Word if headings or page numbers changed.",
            "- Review insertion anchor and spacing visually in Word.",
        ],
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
