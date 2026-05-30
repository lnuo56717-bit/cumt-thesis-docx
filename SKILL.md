---
name: cumt-thesis-docx
description: Format, inspect, clean, and safely edit China University of Mining and Technology undergraduate thesis Word documents. Use when Codex needs to initialize or check a CUMT thesis .doc/.docx file, convert legacy .doc to .docx, insert thesis body text, figures, or tables, update TOC/numbering, fix equations, remove confirmed template residue, or produce Word formatting reports for documents such as 毕设0.6.2.doc based on 附件7：中国矿业大学毕业设计（论文）撰写模板.
---

# CUMT Thesis DOCX

## Highest Priority: DOCX First Rule

When this skill is used, follow this rule before every other workflow:

1. If the input file is `.doc`, do not directly run equation repair, figure insertion, table insertion, TOC update, style application, or any other complex edit.
2. First convert the `.doc` safely to `.docx` through Microsoft Word COM automation.
3. The conversion must use Microsoft Word's `SaveAs2` method.
4. Do not use LibreOffice conversion.
5. Do not overwrite the original `.doc`.
6. Use the converted `.docx` as the only working file for later steps.
7. All later mutations must be based on `.docx`.
8. Keep the original `.doc` only as a backed-up source record; do not directly edit it.

If a user asks for `insert-text`, `insert-figure`, `insert-table`, `fix-equations`, `update-toc`, `apply-styles`, or `format-check` on a `.doc`, stop and run or recommend `convert-doc-to-docx` first. After conversion succeeds, continue only on the generated `.docx` when the user asks for the next operation.

## Overview

Use this skill for China University of Mining and Technology undergraduate graduation design/thesis Word work. Preserve the school template, protect front matter, and prefer Microsoft Word COM automation on Windows.

Default to conservative editing: back up before changes, never overwrite the only original, never use LibreOffice conversion to replace the original, and report uncertain content instead of deleting it.

## Operating Rules

- Always identify the target document and write outputs to a sibling output/report folder unless the user gives another path.
- Always create a timestamped backup before any document mutation.
- Use Windows Microsoft Word COM first. If Word COM is unavailable, write `preflight_report.md` and stop.
- Do not rewrite or reorder the whole document unless the user explicitly asks.
- Do not modify cover, original declaration, integrity commitment, authorization declaration, AI tool form, task book, review sheet, or similar front matter unless the user explicitly targets those sections.
- Do not change thesis wording unless the user explicitly requests polishing or rewriting.
- If deletion is uncertain, write it to `pending_delete_report.md` instead of deleting it.
- After every successful mutation, produce the modified Word file plus `change_report.md`, `format_check_report.md`, and `manual_fix_list.md` when manual work remains.
- Every report must state the actual file path processed.

## Script Quick Start

Run scripts from this skill directory or pass absolute paths:

```bash
python scripts/convert_doc_to_docx.py "毕设0.6.2.doc" --report-dir reports
python scripts/preflight.py --doc "毕设0.6.2_working.docx" --out reports
python scripts/inspect_docx.py --doc "毕设0.6.2_working.docx" --out reports
python scripts/insert_content.py --doc "毕设0.6.2_working.docx" --request examples/insert_request_example.md --out output
python scripts/apply_styles.py --doc "output/毕设0.6.2_working_edited.docx" --out output
python scripts/format_check.py --doc "output/毕设0.6.2_working_edited.docx" --out reports
```

## Modes

### convert-doc-to-docx

Use this mode when the target document is an old Word binary `.doc` file.

Steps:

1. Check that the input file exists and is `.doc` or `.docx`.
2. If the input is already `.docx`, report that no conversion is needed.
3. If the input is `.doc`, create a timestamped backup in `backups/`.
4. Check Microsoft Word COM availability.
5. Open the `.doc` with Microsoft Word COM.
6. Save it as `原文件名_working.docx` with `SaveAs2(FileFormat=16)`.
7. Close the document and quit Word.
8. Verify the output `.docx` exists.
9. Reopen the output `.docx` read-only through Word COM to confirm it is readable.
10. Write `convert_report.md`.
11. If Word COM is unavailable or conversion fails, write `preflight_report.md` and `convert_report.md`, then stop.

Input example:

```text
目标文档：毕设0.6.2.doc
```

Output example:

```text
毕设0.6.2_working.docx
```

### initialize

When first used on a thesis file:

1. If the input is `.doc`, run `convert-doc-to-docx` first.
2. Run `scripts/preflight.py` on the `.docx` to back up the source, check Word COM, and verify the file can be opened read-only.
3. Run `scripts/inspect_docx.py` to scan paragraphs, headings, tables, figures, TOC fields, page fields, references, and likely template residue.
4. Write `structure_check_report.md`.
5. Flag likely template directory, abnormal reference placement, confused page numbering, inconsistent heading levels, and suspect residue.
6. Do not delete anything during initialization.

### insert-text

For requests containing target document, insertion location, bilingual heading, and body:

1. Require `.docx` input. If the user provides `.doc`, stop and convert first.
2. Locate the requested insertion anchor using heading text/number and nearby paragraphs.
3. Insert Chinese heading, optional English heading, and body at the anchor.
4. Apply title/body styles according to the CUMT rules below.
5. Keep front matter untouched.
6. Save a new Word output file.
7. Write `change_report.md` and run `format_check.py`.

### insert-figure

For image insertion:

1. Require `.docx` input. If the user provides `.doc`, stop and convert first.
2. Insert only the supplied image at the requested location.
3. Center the image.
4. Set image width to 70%-90% of the text area and never beyond margins.
5. Put the Chinese and English captions below the image.
6. Use Chinese caption: SimSun, 10.5 pt, centered, single line spacing.
7. Use English caption: Times New Roman, 10.5 pt, centered, single line spacing.
8. Report figure numbering consistency.

### insert-table

For table insertion:

1. Require `.docx` input. If the user provides `.doc`, stop and convert first.
2. Put bilingual table title above the table.
3. Use Chinese title: SimSun, 10.5 pt, centered, single line spacing.
4. Use English title: Times New Roman, 10.5 pt, centered, single line spacing.
5. Use SimSun for Chinese table body and Times New Roman for English text, 10.5 pt.
6. Center the table.
7. Prefer a three-line-table style: top border, header bottom border, bottom border.
8. Auto-fit to page width when needed.
9. Report table numbering consistency.

### fix-equations

Formula repair is allowed only on `.docx`.

1. If the input is `.doc`, first run `convert-doc-to-docx`.
2. After conversion succeeds, report that the generated `.docx` is ready for formula repair.
3. Do not repair equations on `.doc`.
4. Prefer Word native equations or OMML when implementing equation repair.
5. Report any formula that cannot be converted automatically in `equation_check_report.md` and `manual_fix_list.md`.

### clean-template

Clean only confirmed school-template residue, such as example headings about flotation cyclone separation, flotation column experiments, flotation kinetics, cyclone flow structures, example references, example appendix code, template instruction text, and stale statistics like “该论文有图 15 幅，表 26 个，参考文献 160 篇”.

Require `.docx` input. Do not delete AGV thesis content. Put uncertain candidates in `pending_delete_report.md`. After deletion, write `clean_report.md`.

### update-toc

Require `.docx` input. Use Word COM to update fields and TOC only after checking heading levels. The Chinese and English directories should list no deeper than second-level headings. Then check heading continuity and whether figure/table numbers match chapter numbers. Write `toc_check_report.md`.

## CUMT Formatting Rules

- Chinese body: SimSun, 小四/12 pt, fixed 20 pt line spacing.
- English body: Times New Roman, 小四/12 pt, fixed 20 pt line spacing.
- Level 1 Chinese heading: SimHei, 小二/18 pt, bold, centered, single line spacing, 0.5 line before, 0 after.
- Level 1 English heading: Times New Roman, 小二/18 pt, bold, centered, single line spacing, 0 before, 0.5 line after.
- Level 2 Chinese heading: SimHei, 小三/15 pt, fixed 20 pt line spacing, 0.5 line before and after.
- Level 2 English heading: Times New Roman, 小三/15 pt.
- Level 3 heading: SimHei, 四号/14 pt, fixed 20 pt line spacing, 0.5 line before and after. Do not require English translation.
- Chinese abstract title: SimHei, 18 pt, bold, centered, single line spacing, 0.5 line before and after.
- Chinese abstract body: SimSun, 12 pt, fixed 20 pt line spacing; bold the “关键词” label.
- English abstract title `Abstract`: Arial, 18 pt, bold, centered, single line spacing, 0.5 line before and after.
- English abstract body: Times New Roman, 12 pt, fixed 20 pt line spacing; bold the `Keywords` label.
- Figure caption: below figure; Chinese SimSun 10.5 pt, English Times New Roman 10.5 pt, centered, single line spacing.
- Table caption: above table; Chinese SimSun 10.5 pt, English Times New Roman 10.5 pt, centered, single line spacing.
- References title: SimHei, 18 pt, bold, centered, single line spacing, 0.5 line before, 0 after.
- References body: Chinese SimSun 10.5 pt, English Times New Roman 10.5 pt, fixed 20 pt line spacing.
- Translation title: SimHei, 18 pt, bold, centered, single line spacing, 0.5 line before, 0 after.
- Translation body: Chinese SimSun 12 pt fixed 20 pt, English Times New Roman 10.5 pt.

## Reports

Each run should produce the most relevant reports:

- `preflight_report.md`: environment, backup, Word COM availability, stop reasons.
- `convert_report.md`: conversion source, backup, output `.docx`, validation result, and stop reasons.
- `structure_check_report.md`: document structure, headings, TOC, references, page numbering, template residue candidates.
- `change_report.md`: exact insertions or edits made.
- `format_check_report.md`: pass/warn/fail checks by document area.
- `equation_check_report.md`: equation conversion and residual LaTeX/check results.
- `figure_table_check_report.md`: figure/table insertion and numbering checks.
- `missing_figures_report.md`: missing source image list.
- `manual_fix_list.md`: items that require human/Word UI review.
- `pending_delete_report.md`: uncertain residue candidates not deleted.
- `clean_report.md`: confirmed residue removed.
- `toc_check_report.md`: TOC, heading, figure, and table numbering checks.

## Bundled Scripts

- `scripts/common.py`: shared path, backup, report, and `.docx` guard helpers.
- `scripts/convert_doc_to_docx.py`: safely convert `.doc` to `_working.docx` through Microsoft Word COM `SaveAs2`.
- `scripts/preflight.py`: create backup and verify Word COM before any mutation.
- `scripts/inspect_docx.py`: read `.docx` structure through Word COM and write reports.
- `scripts/apply_styles.py`: apply core CUMT paragraph and caption styles to `.docx`.
- `scripts/insert_content.py`: insert text, figures, or markdown tables from a structured request file into `.docx`.
- `scripts/format_check.py`: check common CUMT `.docx` formatting issues and numbering consistency.

These scripts are intentionally conservative. Extend them for project-specific anchors, equation conversion, and school-template edge cases after inspecting the user's converted `.docx` working document.
