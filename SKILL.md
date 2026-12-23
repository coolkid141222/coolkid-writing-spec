---
name: coolkid-writing-spec
description: >-
  Tool-first format linter and packaging toolkit for Chinese course design and
  technical Word (.docx) reports. Use when building, auditing, or submitting
  Chinese .docx reports, checking OOXML fonts/headers/three-line tables/pagination,
  detecting defensive or AI-hedging prose, linting comment-free SQL scripts, or
  packaging cross-platform UTF-8 submission zips.
---

# coolkid-writing-spec

Tool-first format & defensive-prose toolkit for Chinese `.docx` reports. Run the
Python tools below as hard gates instead of relying on manual inspection.

## Tools

| Tool | Purpose | Command |
|---|---|---|
| [lint_docx.py](./scripts/lint_docx.py) | OOXML format + defensive-prose linter | `python3 scripts/lint_docx.py <report.docx>` |
| [lint_sql.py](./scripts/lint_sql.py) | Comment-free & uppercase SQL linter | `python3 scripts/lint_sql.py <sql_dir_or_file>` |
| [pack_utf8_zip.py](./scripts/pack_utf8_zip.py) | Zero-mojibake UTF-8 submission `.zip` | `python3 scripts/pack_utf8_zip.py <out.zip> <paths...>` |
| [render_pages.py](./scripts/render_pages.py) | Export `.docx` to PDF/PNG for visual QA | `python3 scripts/render_pages.py <report.docx> <out_dir>` |

## Workflow

1. **Lint `.docx` format & defensive prose** (must exit `0`):
   ```bash
   python3 scripts/lint_docx.py report.docx --json
   ```
   Optional flags: `--allow-color`, `--allow-abstract`, `--allow-refs`, `--skip-cover-check`, `--fonts "Songti SC,Heiti SC,Times New Roman,Menlo,PingFang SC,STIX Two Math"`.
2. **Visual spot-check** on real rendered pages (catches Pages/Word cell clipping & orphan page breaks):
   ```bash
   python3 scripts/render_pages.py report.docx /tmp/docx_pages
   ```
   Inspect cover, TOC, multi-row tables, code blocks, and figures. Fix any visual defect and re-run step 1.
3. **Lint SQL deliverables** (when SQL scripts are part of submission):
   ```bash
   python3 scripts/lint_sql.py ./sql
   ```
4. **Package UTF-8 `.zip`** (sets ZIP UTF-8 bit 11 `0x0800`, excludes `.md`/`.DS_Store` by default):
   ```bash
   python3 scripts/pack_utf8_zip.py submission.zip report.docx sql figures verification --verify
   ```

## Hard Rules (Enforced by Tools)

- **Cover / Template**: When a reference template (`.docx`/`.pdf`) is provided, keep or mirror the template's cover page directly instead of inventing a new cover. Use `--skip-cover-check` when preserving an official template cover's original styling/breaks.
- **Format**: Pure monochrome (`#000000` three-line tables `1.5pt`/`0.75pt`, no vertical lines, `tblHeader`, `cantSplit`, body `vAlign="top"`), split CJK vs Latin/digit runs (`Songti SC`/`Heiti SC` + `Times New Roman`), explicit `<w:rFonts>` on every header/footer/`PAGE` run, double-sided odd/even headers & outer-edge page numbers, centered H1/captions/figures, zero blank pages, zero Markdown syntax or `▪`/`•`/`●` bullet dots.
- **Diagrams**: Never draw diagrams with Python (`matplotlib`/`Pillow`); use professional vector software (`draw.io`/Visio) with zero text above/below the graphic inside the PNG.
- **Prose (Defensive Check Only)**: Strip defensive hedging & AI filler (`值得注意的是`, `需要指出的是`, `尽管受限于`, `最大限度地避免`, `综上所述`, `由此可见`, `随着…飞速发展`, `坚实基石`, `深度赋能`). State design decisions directly.
