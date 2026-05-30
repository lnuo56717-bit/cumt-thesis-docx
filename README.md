# cumt-thesis-docx

`cumt-thesis-docx` is a Codex Skill for safely working with China University of Mining and Technology undergraduate thesis Word documents.

It is designed for iterative thesis editing where the user repeatedly provides body text, figures, tables, equations, and insertion locations, and Codex updates a Word document without damaging the school template.

## Recommended Workflow

1. When you first receive a `.doc` source manuscript, run `convert-doc-to-docx`.
2. Use the generated `.docx` as the main working document for every later step.
3. Later `insert-text`, `insert-figure`, `insert-table`, `fix-equations`, `update-toc`, and `format-check` operations should process only `.docx`.
4. Do not switch back and forth between `.doc` and `.docx` editing.
5. Recommended naming:
   - `毕设0.6.2.doc`: original file, kept untouched after conversion.
   - `毕设0.6.2_working.docx`: main working file for later edits.
   - `毕设0.6.2_working_ch2_fixed.docx`: chapter-fix version.
   - `毕设0.6.2_working_final.docx`: final version.

## What It Supports

- Convert legacy `.doc` to `.docx` safely with Microsoft Word COM `SaveAs2`.
- Initialize and inspect a CUMT thesis `.docx` file.
- Back up the original before every modification.
- Insert bilingual headings and body text.
- Insert figures with bilingual captions.
- Insert tables with bilingual captions and three-line-table styling.
- Detect likely school-template residue.
- Check heading, TOC, figure, table, reference, equation, and body formatting.
- Produce Markdown reports after each run.

## Safety Defaults

- Do not overwrite the only original document.
- Do not silently convert through LibreOffice.
- Stop if Word COM is unavailable.
- Do not run complex editing on `.doc`; convert to `.docx` first.
- Do not delete uncertain content.
- Do not rewrite front matter unless explicitly requested.
- Do not polish or rewrite thesis content unless explicitly requested.

## Main Files

- `SKILL.md`: instructions Codex should follow when the skill is triggered.
- `scripts/common.py`: shared helpers for reports, backups, and `.docx` input checks.
- `scripts/convert_doc_to_docx.py`: safe `.doc` to `.docx` conversion with Microsoft Word COM.
- `scripts/preflight.py`: backup and Microsoft Word COM preflight.
- `scripts/inspect_docx.py`: `.docx` document structure and residue inspection.
- `scripts/apply_styles.py`: core CUMT formatting application.
- `scripts/insert_content.py`: insert text, figure, or table from a structured request.
- `scripts/format_check.py`: formatting and numbering checks.
- `examples/insert_request_example.md`: example request format for insertions.

## Typical Use

```powershell
python .cumtskill\cumt-thesis-docx\scripts\convert_doc_to_docx.py "C:\Users\lenovo\Desktop\毕设0.6.2.doc" --report-dir reports
python .cumtskill\cumt-thesis-docx\scripts\preflight.py --doc "C:\Users\lenovo\Desktop\毕设0.6.2_working.docx" --out reports
python .cumtskill\cumt-thesis-docx\scripts\inspect_docx.py --doc "C:\Users\lenovo\Desktop\毕设0.6.2_working.docx" --out reports
python .cumtskill\cumt-thesis-docx\scripts\insert_content.py --doc "C:\Users\lenovo\Desktop\毕设0.6.2_working.docx" --request ".cumtskill\cumt-thesis-docx\examples\insert_request_example.md" --out output
python .cumtskill\cumt-thesis-docx\scripts\format_check.py --doc "output\毕设0.6.2_working_edited.docx" --out reports
```

## Notes

The scripts are intentionally conservative framework implementations. They are structured for later expansion after testing against the converted `.docx` working document and the school template document.
