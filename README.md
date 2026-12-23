# coolkid-writing-spec

Tool-first Agent Skill & Python lint toolkit for Chinese course design and technical Word (`.docx`) reports.

## What It Checks

- **Format Lint (`scripts/lint_docx.py`)**: ZIP/XML validity, `updateFields` & `evenAndOddHeaders`, A4 margins, cover/TOC/body section isolation, double-sided outer-edge page numbers, ZIP-wide `<w:rFonts>` whitelist & theme-font stripping, CJK vs Latin/digit run splitting, monochrome academic three-line tables (`tblHeader`, `cantSplit`, `tblW == sum(gridCol)`), figure centering/sizing, zero Markdown leaks or `▪`/`•`/`●` bullet dots.
- **Defensive-Prose Lint (`C01_DEFENSIVE_PROSE`)**: Detects defensive hedging and AI filler (`值得注意的是`, `需要指出的是`, `尽管受限于`, `最大限度地避免`, `综上所述`, `随着…飞速发展`, etc.) without prescribing domain content.
- **SQL Lint (`scripts/lint_sql.py`)**: Zero comments (`--`, `/* */`, `#`, inline `COMMENT`), uppercase core SQL keywords, LF endings, no trailing whitespace.
- **UTF-8 Packager (`scripts/pack_utf8_zip.py`)**: Sets ZIP UTF-8 bit 11 (`0x0800`) to eliminate Chinese filename mojibake across macOS / Windows / QQ, excludes `.md` and OS clutter, and verifies extraction.
- **Visual Renderer (`scripts/render_pages.py`)**: Exports `.docx` via macOS Pages or LibreOffice to PNG pages for visual QA.

## Quick Start

```bash
pip install python-docx lxml

python3 scripts/lint_docx.py report.docx
python3 scripts/lint_sql.py ./sql
python3 scripts/pack_utf8_zip.py submission.zip report.docx sql figures --verify
```

## Install as an Agent Skill

```bash
git clone https://github.com/coolkid141222/coolkid-writing-spec.git ~/.agents/skills/coolkid-writing-spec
```
