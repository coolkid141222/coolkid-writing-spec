#!/usr/bin/env python3
"""OOXML format & defensive-prose linter for Chinese Word (.docx) reports.

Focuses strictly on:
  - Format compliance (ZIP/XML, fonts, CJK/Latin run split, headers/footers,
    double-sided page numbers, monochrome three-line tables, figures, pagination,
    Markdown/bullet-dot leaks).
  - Defensive / AI-hedging prose detection (does NOT prescribe domain content).

Exit codes:
  0  All checks passed
  1  One or more checks failed
  2  Invalid CLI usage or unreadable file
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from dataclasses import asdict, dataclass
from typing import Iterable

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from lxml import etree

W_NS = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
THEME_ATTRS = (qn("w:asciiTheme"), qn("w:hAnsiTheme"), qn("w:eastAsiaTheme"), qn("w:cstheme"))
FONT_ATTRS = ("ascii", "hAnsi", "eastAsia", "cs")

DEFAULT_ALLOWED_FONTS = {
    "Songti SC",
    "Heiti SC",
    "Times New Roman",
    "Menlo",
    "PingFang SC",
    "STIX Two Math",
    "SimSun",
    "SimHei",
    "Consolas",
    "Cambria Math",
}

FORBIDDEN_COLOR_HEX = {
    "1B4F72", "2E86C1", "1F4E79", "1F3A52", "F4F8FB", "D0DCE8", "EBF5FB",
    "2F5496", "4472C4", "5B9BD5", "D9E1F2", "0070C0",
}

DEFENSIVE_PATTERNS: list[tuple[str, str]] = [
    ("defensive_hedge", r"值得注意的是"),
    ("defensive_hedge", r"需要指出的是"),
    ("defensive_hedge", r"需要特别说明的是"),
    ("defensive_hedge", r"不可否认的是"),
    ("defensive_hedge", r"尽管受限于"),
    ("defensive_hedge", r"最大限度地避免"),
    ("defensive_hedge", r"从工程实践的角度"),
    ("defensive_hedge", r"在很大程度上"),
    ("ai_cliche", r"随着.{0,12}飞速发展"),
    ("ai_cliche", r"智能化浪潮|数字化浪潮"),
    ("ai_cliche", r"坚实基石|深度赋能|闭环支撑|全方位赋能"),
    ("ai_cliche", r"综上所述|由此可见"),
    ("placeholder", r"附上代码|把[A-Z]\d+-[A-Z]\d+补上|XXXXXX|\bTODO\b|\bTBD\b"),
]


@dataclass
class CheckResult:
    rule_id: str
    passed: bool
    message: str
    details: list[str]


def _is_code_paragraph(p) -> bool:
    shd = p._p.xpath("./w:pPr/w:shd")
    fill = (shd[0].get(qn("w:fill")) or "").upper() if shd else ""
    return fill in ("F7F7F7", "F7F9FA", "F5F5F5")


def lint_docx(
    docx_path: str,
    *,
    allowed_fonts: set[str],
    allow_color: bool = False,
    allow_abstract: bool = False,
    allow_refs: bool = False,
    allow_chapter_summary: bool = False,
    require_double_sided: bool = True,
    skip_cover_check: bool = False,
) -> list[CheckResult]:
    results: list[CheckResult] = []

    def add(rule_id: str, ok: bool, msg: str, details: Iterable[str] = ()) -> None:
        results.append(CheckResult(rule_id, ok, msg, list(details)[:20]))

    if not os.path.isfile(docx_path):
        add("F00_EXISTS", False, f"File not found: {docx_path}")
        return results

    with zipfile.ZipFile(docx_path, "r") as zf:
        names = sorted(zf.namelist())

        # F01: ZIP & XML integrity
        dir_entries = [n for n in names if n.endswith("/")]
        xml_errs = []
        for n in names:
            if n.endswith((".xml", ".rels")):
                try:
                    etree.fromstring(zf.read(n))
                except Exception as exc:
                    xml_errs.append(f"{n}: {exc}")
        add(
            "F01_ZIP_XML",
            not dir_entries and not xml_errs,
            "ZIP and OOXML XML integrity" if not (dir_entries or xml_errs) else "ZIP/XML errors found",
            [f"dir:{d}" for d in dir_entries] + xml_errs,
        )
        if xml_errs:
            return results

        # F02: settings.xml updateFields & evenAndOddHeaders
        settings_xml = etree.fromstring(zf.read("word/settings.xml"))
        uf = settings_xml.find(qn("w:updateFields"))
        eao = settings_xml.find(qn("w:evenAndOddHeaders"))
        s_errs = []
        if uf is None or uf.get(qn("w:val")) != "true":
            s_errs.append("missing <w:updateFields w:val='true'/>")
        if require_double_sided and eao is None:
            s_errs.append("missing <w:evenAndOddHeaders/>")
        add("F02_SETTINGS", not s_errs, "word/settings.xml flags valid" if not s_errs else "settings.xml flags missing", s_errs)

        # F04: ZIP-wide XML font whitelist + theme stripping + header/footer rFonts
        bad_fonts: list[str] = []
        theme_leaks: list[str] = []
        missing_hf_rfonts: list[str] = []
        font_xml_re = re.compile(r"^word/(document|styles|stylesWithEffects|numbering|footnotes|endnotes|(header|footer)\d*)\.xml$")
        hf_xml_re = re.compile(r"^word/(header|footer)\d*\.xml$")
        for n in names:
            if not font_xml_re.match(n):
                continue
            xroot = etree.fromstring(zf.read(n))
            for rf in xroot.xpath(".//w:rFonts", namespaces=W_NS):
                for ta in THEME_ATTRS:
                    if ta in rf.attrib:
                        theme_leaks.append(f"{n}:{ta.split('}')[-1]}={rf.attrib[ta]}")
                for attr in FONT_ATTRS:
                    val = rf.get(qn(f"w:{attr}"))
                    if val and val not in allowed_fonts:
                        bad_fonts.append(f"{n}:w:{attr}={val}")
            if hf_xml_re.match(n):
                for r_i, r_el in enumerate(xroot.xpath(".//w:r", namespaces=W_NS)):
                    rpr = r_el.find(qn("w:rPr"))
                    rf = rpr.find(qn("w:rFonts")) if rpr is not None else None
                    if rf is None or not any(rf.get(qn(f"w:{a}")) in allowed_fonts for a in FONT_ATTRS):
                        missing_hf_rfonts.append(f"{n}#r{r_i}")
        f04_errs = sorted(set(bad_fonts))[:10] + sorted(set(theme_leaks))[:10] + missing_hf_rfonts[:10]
        add(
            "F04_FONTS",
            not f04_errs,
            "ZIP-wide font whitelist, zero theme leaks, explicit header/footer rFonts" if not f04_errs else "Font leaks or missing header/footer rFonts",
            f04_errs,
        )

        # F06: Monochrome check
        if not allow_color:
            color_hits = []
            for n in names:
                if n in ("word/document.xml", "word/styles.xml") or hf_xml_re.match(n):
                    txt = zf.read(n).decode("utf-8", errors="ignore").upper()
                    for hx in FORBIDDEN_COLOR_HEX:
                        if hx in txt:
                            color_hits.append(f"{n}:#{hx}")
            add(
                "F06_MONOCHROME",
                not color_hits,
                "Pure monochrome academic palette (0 forbidden accent hexes)" if not color_hits else "Non-monochrome accent colors found",
                sorted(set(color_hits)),
            )

        # F10a: Markdown bullet dots
        doc_xml_root = etree.fromstring(zf.read("word/document.xml"))
        dot_hits = []
        for p_el in doc_xml_root.xpath(".//w:p", namespaces=W_NS):
            p_txt = "".join(p_el.xpath(".//w:t/text()", namespaces=W_NS)).lstrip(" \t\u00a0\u3000")
            if p_txt.startswith(("▪", "•", "●")):
                dot_hits.append(p_txt[:45])
        add(
            "F10_BULLET_DOTS",
            not dot_hits,
            "Zero Markdown bullet dots (▪/•/●)" if not dot_hits else f"{len(dot_hits)} paragraphs start with ▪/•/●",
            dot_hits,
        )

    doc = Document(docx_path)

    # F03: Sections, A4 size, double-sided headers/footers, zero cover page break
    sec_errs = []
    if len(doc.sections) < 2:
        sec_errs.append(f"Expected >= 2 sections, found {len(doc.sections)}")
    else:
        body_sec_idx = len(doc.sections) - 1
        toc_sec_idx = len(doc.sections) - 2 if len(doc.sections) >= 3 else -1
        for s_idx, sec in enumerate(doc.sections):
            w_cm, h_cm = sec.page_width.cm, sec.page_height.cm
            if not (20.9 <= w_cm <= 21.1 and 29.6 <= h_cm <= 29.8):
                sec_errs.append(f"Sec {s_idx}: non-A4 {w_cm:.2f}x{h_cm:.2f}cm")
            if sec.different_first_page_header_footer:
                sec_errs.append(f"Sec {s_idx}: different_first_page_header_footer must be False")
            hdr = "".join(p.text for p in sec.header.paragraphs).strip()
            ehdr = "".join(p.text for p in sec.even_page_header.paragraphs).strip()
            ftr_xml = etree.tostring(sec.footer._element, encoding="unicode")
            eftr_xml = etree.tostring(sec.even_page_footer._element, encoding="unicode")
            pg_num = sec._sectPr.find(qn("w:pgNumType"))
            pg_fmt = pg_num.get(qn("w:fmt")) if pg_num is not None else None
            pg_start = pg_num.get(qn("w:start")) if pg_num is not None else None
            if s_idx == 0:
                if not skip_cover_check and (hdr or ehdr or "PAGE" in ftr_xml or "PAGE" in eftr_xml):
                    sec_errs.append("Sec 0 (Cover): must have empty odd/even header & footer")
            elif s_idx == toc_sec_idx:
                if "PAGE" not in ftr_xml or pg_fmt != "upperRoman" or pg_start != "1":
                    sec_errs.append(f"Sec {s_idx} (TOC): expected upperRoman start=1, got fmt={pg_fmt} start={pg_start}")
            elif s_idx == body_sec_idx:
                if not hdr or "PAGE" not in ftr_xml or pg_fmt != "decimal" or pg_start != "1":
                    sec_errs.append(f"Sec {s_idx} (Body): expected header + decimal start=1")
                if require_double_sided:
                    odd_al = sec.footer.paragraphs[0].alignment if sec.footer.paragraphs else None
                    even_al = sec.even_page_footer.paragraphs[0].alignment if sec.even_page_footer.paragraphs else None
                    if not ehdr or "PAGE" not in eftr_xml or odd_al != WD_ALIGN_PARAGRAPH.RIGHT or even_al != WD_ALIGN_PARAGRAPH.LEFT:
                        sec_errs.append(f"Sec {s_idx} (Body): double-sided outer-edge footer mismatch (odd={odd_al}, even={even_al})")

    # Verify Sec 0 has no internal page break (prevents sparse Page 2)
    if not skip_cover_check:
        for idx_b, child in enumerate(doc.element.body):
            ppr = child.find(qn("w:pPr")) if child.tag == qn("w:p") else None
            for pbb in child.xpath(".//w:pageBreakBefore"):
                if pbb.get(qn("w:val"), "1") not in ("0", "false"):
                    sec_errs.append(f"Sec 0 contains pageBreakBefore at body[{idx_b}]")
            if child.xpath(".//w:br[@w:type='page']"):
                sec_errs.append(f"Sec 0 contains manual page break at body[{idx_b}]")
            if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
                break

    add("F03_SECTIONS", not sec_errs, f"All {len(doc.sections)} sections pass A4, headers/footers, and cover layout" if not sec_errs else "Section/header/footer issues", sec_errs)

    # F05: Run-level CJK vs ASCII split
    mixed_runs = []
    for p in doc.paragraphs:
        if _is_code_paragraph(p):
            continue
        if p.style and p.style.name in ("Heading 1", "Heading 2", "Heading 3", "Normal"):
            for r in p.runs:
                t = r.text or ""
                if re.search(r"[\u4e00-\u9fff]", t) and re.search(r"[A-Za-z0-9]", t):
                    mixed_runs.append(t[:40])
    add(
        "F05_MIXED_RUNS",
        not mixed_runs,
        "Zero mixed CJK+ASCII single runs in headings/body" if not mixed_runs else f"{len(mixed_runs)} mixed CJK+ASCII runs",
        mixed_runs,
    )

    # F07: Headings centered + zero indent + zero empty page-break paragraphs
    h_errs = []
    h1_paras = [p for p in doc.paragraphs if p.style and p.style.name == "Heading 1"]
    for i, p in enumerate(h1_paras):
        if p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            h_errs.append(f"H1 not centered: {p.text[:30]}")
        if i == 0 and p.paragraph_format.page_break_before:
            h_errs.append(f"First H1 has page_break_before=True (blank page risk): {p.text[:30]}")
        if i > 0 and not p.paragraph_format.page_break_before:
            h_errs.append(f"H1 missing page_break_before=True: {p.text[:30]}")
    for p in doc.paragraphs:
        if p.style and p.style.name in ("Heading 1", "Heading 2", "Heading 3"):
            ppr = p._p.pPr
            ind = ppr.find(qn("w:ind")) if ppr is not None else None
            if ind is not None:
                fl = ind.get(qn("w:firstLine"))
                flc = ind.get(qn("w:firstLineChars"))
                if (fl and fl != "0") or (flc and flc != "0"):
                    h_errs.append(f"Heading non-zero indent: {p.text[:30]}")
    for idx_p, p in enumerate(doc.paragraphs):
        if not p.text.strip() and not p._p.xpath(".//w:drawing"):
            if p.paragraph_format.page_break_before or p._p.xpath(".//w:br[@w:type='page']"):
                h_errs.append(f"Empty page-break paragraph at index {idx_p}")
    add("F07_HEADINGS_PAGINATION", not h_errs, "Headings centered, zero-indent, clean pagination" if not h_errs else "Heading/pagination defects", h_errs)

    # F08: Tables (fixed layout, tblW==gridCol, tblHeader, cantSplit, shd='clear', three-line)
    t_errs = []
    three_line_cnt = 0
    for t_idx, tbl in enumerate(doc.tables):
        # Skip 3-col single-row equation layout tables
        if len(tbl.columns) == 3 and len(tbl.rows) == 1 and re.match(r"^\(\d+-\d+\)$", tbl.rows[0].cells[2].text.strip()):
            continue
        tblPr = tbl._tbl.tblPr
        layout = tblPr.find(qn("w:tblLayout"))
        if layout is None or layout.get(qn("w:type")) != "fixed":
            t_errs.append(f"T{t_idx}: missing tblLayout=fixed")
        tblW = tblPr.find(qn("w:tblW"))
        grid_cols = tbl._tbl.tblGrid.findall(qn("w:gridCol")) if tbl._tbl.tblGrid is not None else []
        if tblW is None or not grid_cols:
            t_errs.append(f"T{t_idx}: missing tblW or tblGrid")
        else:
            w_val = int(tblW.get(qn("w:w")))
            g_sum = sum(int(gc.get(qn("w:w"))) for gc in grid_cols)
            if abs(w_val - g_sum) > 2:
                t_errs.append(f"T{t_idx}: tblW={w_val} != sum(gridCol)={g_sum}")
        if len(tbl.columns) > 1:
            tr0_pr = tbl.rows[0]._tr.trPr
            if tr0_pr is None or tr0_pr.find(qn("w:tblHeader")) is None:
                t_errs.append(f"T{t_idx}: missing tblHeader on row 0")
            for r_i, row in enumerate(tbl.rows):
                tr_pr = row._tr.trPr
                if tr_pr is None or tr_pr.find(qn("w:cantSplit")) is None:
                    t_errs.append(f"T{t_idx} R{r_i}: missing cantSplit")
            bdrs = tblPr.find(qn("w:tblBorders"))
            if bdrs is not None:
                top_el, bot_el = bdrs.find(qn("w:top")), bdrs.find(qn("w:bottom"))
                iv_el, ih_el = bdrs.find(qn("w:insideV")), bdrs.find(qn("w:insideH"))
                if (
                    top_el is not None and top_el.get(qn("w:sz")) == "12"
                    and bot_el is not None and bot_el.get(qn("w:sz")) == "12"
                    and (iv_el is None or iv_el.get(qn("w:val")) == "none")
                    and (ih_el is None or ih_el.get(qn("w:val")) == "none")
                ):
                    three_line_cnt += 1
        for shd in tbl._tbl.xpath(".//w:shd"):
            if shd.get(qn("w:val")) != "clear":
                t_errs.append(f"T{t_idx}: non-clear w:shd")
                break
    add(
        "F08_TABLES",
        not t_errs,
        f"All {len(doc.tables)} tables pass fixed layout, tblHeader/cantSplit ({three_line_cnt} three-line tables)" if not t_errs else "Table layout defects",
        t_errs,
    )

    # F09: Figures centered, zero-indent, keep_with_next, within A4 bounds
    fig_errs = []
    for idx, shp in enumerate(doc.inline_shapes, 1):
        w_cm, h_cm = shp.width / 360000.0, shp.height / 360000.0
        if w_cm > 15.1 or h_cm > 20.6:
            fig_errs.append(f"Img{idx}: oversized {w_cm:.2f}x{h_cm:.2f}cm")
    for p in doc.paragraphs:
        if p._p.xpath(".//w:drawing"):
            if p.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                fig_errs.append("Figure paragraph not centered")
            if not p.paragraph_format.keep_with_next:
                fig_errs.append("Figure paragraph missing keep_with_next=True")
            ppr = p._p.pPr
            ind = ppr.find(qn("w:ind")) if ppr is not None else None
            if ind is not None and ((ind.get(qn("w:firstLine")) not in (None, "0")) or (ind.get(qn("w:firstLineChars")) not in (None, "0"))):
                fig_errs.append("Figure paragraph has non-zero first-line indent")
    add("F09_FIGURES", not fig_errs, f"All {len(doc.inline_shapes)} figures centered, zero-indent, within A4" if not fig_errs else "Figure layout defects", fig_errs)

    # Collect non-code text for F10, F11, C01
    non_code_blocks: list[tuple[str, str]] = []
    for idx_p, p in enumerate(doc.paragraphs):
        if not _is_code_paragraph(p) and p.text.strip():
            non_code_blocks.append((f"P{idx_p}", p.text))
    for t_idx, tbl in enumerate(doc.tables):
        for r_i, row in enumerate(tbl.rows):
            for c_i, cell in enumerate(row.cells):
                if cell.text.strip():
                    non_code_blocks.append((f"T{t_idx}R{r_i}C{c_i}", cell.text))

    # F10b: Markdown syntax leaks
    md_errs = []
    md_pats = (("**", r"\*\*"), ("<u>", r"</?u>"), ("img_md", r"!\[.*?\]\(.*?\)"), ("heading_md", r"(?m)^#{1,6}\s"), ("backtick", r"`"))
    for loc, txt in non_code_blocks:
        for name, pat in md_pats:
            if re.search(pat, txt):
                md_errs.append(f"{loc}:{name}: {txt[:40]}")
    add("F10_MARKDOWN_LEAKS", not md_errs, "Zero Markdown syntax leaks in body/tables" if not md_errs else "Markdown syntax leaks found", md_errs)

    # F11: Unwanted thesis sections (Abstract / References / 本章小结)
    extra_errs = []
    if not allow_abstract:
        for loc, txt in non_code_blocks:
            if txt.strip() in ("摘  要", "摘要", "Abstract"):
                extra_errs.append(f"{loc}: unexpected Abstract heading '{txt.strip()}'")
    if not allow_refs:
        for loc, txt in non_code_blocks:
            if "参考文献" in txt:
                extra_errs.append(f"{loc}: unexpected 参考文献")
            for m in re.finditer(r"\[(\d{1,2})(?:\s*[-–,，]\s*\d{1,2})*\]", txt):
                if 1 <= int(m.group(1)) <= 20:
                    extra_errs.append(f"{loc}: orphan citation {m.group(0)}")
    if not allow_chapter_summary:
        for loc, txt in non_code_blocks:
            if "本章小结" in txt:
                extra_errs.append(f"{loc}: unexpected 本章小结")
    add("F11_EXTRA_SECTIONS", not extra_errs, "No unwanted thesis padding sections" if not extra_errs else "Unwanted sections/orphan citations found", extra_errs)

    # C01: Defensive / AI-hedging prose lint (content check limited strictly to defensive style)
    def_hits = []
    for loc, txt in non_code_blocks:
        for kind, pat in DEFENSIVE_PATTERNS:
            m = re.search(pat, txt)
            if m:
                start = max(0, m.start() - 10)
                end = min(len(txt), m.end() + 18)
                def_hits.append(f"{loc} [{kind}] '...{txt[start:end]}...'")
    add(
        "C01_DEFENSIVE_PROSE",
        not def_hits,
        "Zero defensive hedging / AI-fluff / placeholder phrases" if not def_hits else f"Found {len(def_hits)} defensive/hedging phrases",
        def_hits,
    )

    return results


def main() -> int:
    ap = argparse.ArgumentParser(description="Lint Chinese Word (.docx) report format and defensive prose.")
    ap.add_argument("docx", help="Path to target .docx file")
    ap.add_argument("--json", action="store_true", help="Output JSON report")
    ap.add_argument("--fonts", help="Comma-separated allowed font whitelist")
    ap.add_argument("--allow-color", action="store_true", help="Skip monochrome color check")
    ap.add_argument("--allow-abstract", action="store_true", help="Allow 摘要 / Abstract headings")
    ap.add_argument("--allow-refs", action="store_true", help="Allow 参考文献 and [1]-[20] citations")
    ap.add_argument("--allow-chapter-summary", action="store_true", help="Allow 本章小结 subsections")
    ap.add_argument("--single-sided", action="store_true", help="Do not require odd/even double-sided headers/footers")
    ap.add_argument("--skip-cover-check", action="store_true", help="Preserve an official template cover without enforcing Sec 0 cover rules")
    args = ap.parse_args()

    allowed = set(f.strip() for f in args.fonts.split(",") if f.strip()) if args.fonts else set(DEFAULT_ALLOWED_FONTS)
    results = lint_docx(
        args.docx,
        allowed_fonts=allowed,
        allow_color=args.allow_color,
        allow_abstract=args.allow_abstract,
        allow_refs=args.allow_refs,
        allow_chapter_summary=args.allow_chapter_summary,
        require_double_sided=not args.single_sided,
        skip_cover_check=args.skip_cover_check,
    )

    ok = all(r.passed for r in results)
    if args.json:
        print(json.dumps({"ok": ok, "file": args.docx, "checks": [asdict(r) for r in results]}, ensure_ascii=False, indent=2))
    else:
        print(f"Linting: {args.docx}")
        for r in results:
            tag = "PASS" if r.passed else "FAIL"
            print(f"  [{tag}] {r.rule_id}: {r.message}")
            for d in r.details:
                print(f"         - {d}")
        passed_cnt = sum(1 for r in results if r.passed)
        print(f"Summary: {passed_cnt}/{len(results)} passed.")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
