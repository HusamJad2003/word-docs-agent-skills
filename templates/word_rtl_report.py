"""Starter template: generate a clean bilingual LTR/RTL Microsoft Word (.docx) report.

Uses python-docx Styles (no manual bolding), Section Breaks (Portrait/Landscape),
native ECMA-376/OOXML <w:bidi/> & <w:rtl/> flags for Arabic, clean horizontal table
borders (no heavy All Borders cage), and dynamic PAGE / NUMPAGES fields.

Usage:
    python word_rtl_report.py --lang ar --out report_ar.docx
    python word_rtl_report.py --lang en --out report_en.docx
"""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path
from typing import Sequence

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


PALETTE = {
    "primary": "1B3A5C",
    "accent": "0F766E",
    "ink": "0F172A",
    "muted": "475569",
    "rule": "CBD5E1",
    "zebra": "F8FAFC",
}


def set_para_bidi(paragraph, is_rtl: bool) -> None:
    """Set paragraph-level OOXML <w:bidi/> and alignment cleanly (never reverse strings)."""
    p_pr = paragraph._p.get_or_add_pPr()
    for existing in p_pr.findall(qn("w:bidi")):
        p_pr.remove(existing)
    if is_rtl:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        p_pr.append(bidi)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


def set_run_fonts(run, font_name: str, is_rtl: bool, lang_code: str = "ar-SA") -> None:
    """Populate all 4 font slots and BCP-47 lang tag for crisp Arabic & Latin."""
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)

    lang = r_pr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        r_pr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:bidi"), lang_code)

    for existing in r_pr.findall(qn("w:rtl")):
        r_pr.remove(existing)
    for existing in r_pr.findall(qn("w:bCs")):
        r_pr.remove(existing)
    if is_rtl:
        rtl = OxmlElement("w:rtl")
        rtl.set(qn("w:val"), "1")
        r_pr.append(rtl)
        if run.bold:
            r_pr.append(OxmlElement("w:bCs"))


def set_section_bidi(section, is_rtl: bool) -> None:
    sect_pr = section._sectPr
    for existing in sect_pr.findall(qn("w:bidi")):
        sect_pr.remove(existing)
    if is_rtl:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        sect_pr.append(bidi)


def set_table_rtl_and_borders(table, is_rtl: bool) -> None:
    """Apply clean horizontal rules only (zero heavy box grid) and optional RTL flow."""
    tbl_pr = table._tbl.tblPr
    for existing in tbl_pr.findall(qn("w:bidiVisual")):
        tbl_pr.remove(existing)
    if is_rtl:
        tbl_pr.append(OxmlElement("w:bidiVisual"))

    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    borders = OxmlElement("w:tblBorders")
    for side, val, color, sz in (
        ("top", "single", PALETTE["primary"], "12"),
        ("bottom", "single", PALETTE["primary"], "12"),
        ("insideH", "single", PALETTE["rule"], "4"),
        ("left", "none", "auto", "0"),
        ("right", "none", "auto", "0"),
        ("insideV", "none", "auto", "0"),
    ):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tbl_pr.append(borders)


def shade_cell(cell, hex_color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(existing)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)


def set_cell_padding(cell, top: int = 80, bottom: int = 80, left: int = 120, right: int = 120) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for existing in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(existing)
    mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tc_pr.append(mar)


def add_page_number_field(paragraph, prefix: str, separator: str, font_name: str, is_rtl: bool) -> None:
    """Insert dynamic OOXML PAGE / NUMPAGES fields (never hardcode page numbers)."""
    r1 = paragraph.add_run(prefix)
    set_run_fonts(r1, font_name, is_rtl)
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGBColor.from_string(PALETTE["muted"])

    for fld_name, sep_after in (("PAGE", separator), ("NUMPAGES", "")):
        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {fld_name} "
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        run = paragraph.add_run()
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor.from_string(PALETTE["muted"])
        run._r.append(begin)
        run._r.append(instr)
        run._r.append(end)
        if sep_after:
            r_sep = paragraph.add_run(sep_after)
            set_run_fonts(r_sep, font_name, is_rtl)
            r_sep.font.size = Pt(8.5)
            r_sep.font.color.rgb = RGBColor.from_string(PALETTE["muted"])


def add_styled_table(
    doc: Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    font_name: str,
    is_rtl: bool,
) -> None:
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    set_table_rtl_and_borders(table, is_rtl)

    hdr_row = table.rows[0]
    tr_pr = hdr_row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))  # Repeat header on page break
    for idx, label in enumerate(headers):
        cell = hdr_row.cells[idx]
        shade_cell(cell, PALETTE["primary"])
        set_cell_padding(cell, top=100, bottom=100, left=120, right=120)
        p = cell.paragraphs[0]
        set_para_bidi(p, is_rtl)
        run = p.add_run(label)
        run.bold = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        set_run_fonts(run, font_name, is_rtl)

    for r_idx, values in enumerate(rows):
        row = table.rows[r_idx + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        bg = PALETTE["zebra"] if r_idx % 2 == 1 else None
        for c_idx, val in enumerate(values):
            cell = row.cells[c_idx]
            if bg:
                shade_cell(cell, bg)
            set_cell_padding(cell)
            p = cell.paragraphs[0]
            set_para_bidi(p, is_rtl)
            text = str(val)
            run = p.add_run(text)
            run.font.size = Pt(9.5)
            run.font.color.rgb = RGBColor.from_string(PALETTE["ink"])
            has_ar = any("\u0600" <= ch <= "\u06FF" for ch in text)
            set_run_fonts(run, font_name, is_rtl and has_ar)


def configure_styles(doc: Document, font_name: str) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(PALETTE["ink"])
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25

    for style_name, size, color in (
        ("Heading 1", 16, PALETTE["primary"]),
        ("Heading 2", 12.5, PALETTE["accent"]),
    ):
        st = doc.styles[style_name]
        st.font.name = font_name
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(14)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.keep_with_next = True


def build_report(lang: str, output_path: Path, paper: str = "A4") -> Path:
    is_rtl = lang.lower().startswith("ar")
    font_name = "Segoe UI"
    doc = Document()
    configure_styles(doc, font_name)

    sec = doc.sections[0]
    if paper.upper() == "A4":
        sec.page_width = Inches(8.27)
        sec.page_height = Inches(11.69)
    else:
        sec.page_width = Inches(8.5)
        sec.page_height = Inches(11.0)
    sec.top_margin = Inches(0.75)
    sec.bottom_margin = Inches(0.75)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)
    sec.different_first_page_header_footer = True
    set_section_bidi(sec, is_rtl)

    hdr_p = sec.header.paragraphs[0]
    set_para_bidi(hdr_p, is_rtl)
    hr = hdr_p.add_run(
        "تقرير تنفيذي — قالب Word RTL منظم"
        if is_rtl
        else "Executive Report — Structured Word Template"
    )
    hr.font.size = Pt(8.5)
    hr.font.color.rgb = RGBColor.from_string(PALETTE["muted"])
    set_run_fonts(hr, font_name, is_rtl)

    ftr_p = sec.footer.paragraphs[0]
    set_para_bidi(ftr_p, is_rtl)
    if is_rtl:
        add_page_number_field(ftr_p, "صفحة ", " من ", font_name, True)
    else:
        add_page_number_field(ftr_p, "Page ", " of ", font_name, False)

    h1 = doc.add_heading(level=1)
    set_para_bidi(h1, is_rtl)
    tr = h1.add_run(
        "التقرير التنفيذي للعمليات الربع سنوية"
        if is_rtl
        else "Quarterly Operations Executive Report"
    )
    tr.bold = True
    set_run_fonts(tr, font_name, is_rtl)

    meta = doc.add_paragraph()
    set_para_bidi(meta, is_rtl)
    mr = meta.add_run(
        f"التاريخ: {date.today().isoformat()}  |  الإصدار: v1.1.0"
        if is_rtl
        else f"Date: {date.today().isoformat()}  |  Template Version: v1.1.0"
    )
    mr.font.size = Pt(9.5)
    mr.font.color.rgb = RGBColor.from_string(PALETTE["muted"])
    set_run_fonts(mr, font_name, is_rtl)

    h2 = doc.add_heading(level=2)
    set_para_bidi(h2, is_rtl)
    r2 = h2.add_run("1. الملخص التنفيذي" if is_rtl else "1. Executive Summary")
    r2.bold = True
    set_run_fonts(r2, font_name, is_rtl)

    body = doc.add_paragraph()
    set_para_bidi(body, is_rtl)
    br = body.add_run(
        "يعتمد هذا المستند على أنماط Word الرسمية وفواصل الأقسام وتنسيق العربية الأصلي (bidi XML) دون عكس النص."
        if is_rtl
        else "This document uses native Word Heading Styles, Section Breaks for mixed orientations, clean horizontal borders, and dynamic PAGE/NUMPAGES fields."
    )
    set_run_fonts(br, font_name, is_rtl)

    # Section 2: Landscape appendix via Section Break (Next Page)
    land = doc.add_section(WD_SECTION.NEW_PAGE)
    land.orientation = WD_ORIENT.LANDSCAPE
    land.page_width, land.page_height = sec.page_height, sec.page_width
    land.different_first_page_header_footer = False
    land.header.is_linked_to_previous = True
    land.footer.is_linked_to_previous = True
    set_section_bidi(land, is_rtl)

    h2_l = doc.add_heading(level=2)
    set_para_bidi(h2_l, is_rtl)
    rl = h2_l.add_run(
        "2. ملحق جدول الأداء (أفقي Landscape)"
        if is_rtl
        else "2. Wide KPI Appendix (Landscape Section)"
    )
    rl.bold = True
    set_run_fonts(rl, font_name, is_rtl)

    if is_rtl:
        headers = ("البند", "الرمز", "المستهدف", "الفعلي", "الحالة")
        rows = (
            ("إنجاز التقارير", "KPI-01", "95%", "97%", "ممتاز"),
            ("جودة البيانات", "KPI-02", "98%", "96%", "قيد المتابعة"),
            ("الالتزام بالموعد", "KPI-03", "100%", "100%", "مكتمل"),
        )
    else:
        headers = ("Metric", "Code", "Target", "Actual", "Status")
        rows = (
            ("On-Time Delivery", "KPI-01", "95%", "97%", "On Track"),
            ("Data Quality Score", "KPI-02", "98%", "96%", "Watch"),
            ("Policy Compliance", "KPI-03", "100%", "100%", "Complete"),
        )
    add_styled_table(doc, headers, rows, font_name, is_rtl)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate a clean LTR/RTL Word report template.")
    parser.add_argument("--lang", choices=("en", "ar"), default="en")
    parser.add_argument("--paper", choices=("A4", "Letter"), default="A4")
    parser.add_argument("--out", type=Path, default=Path("sample_report.docx"))
    args = parser.parse_args()
    path = build_report(args.lang, args.out, args.paper)
    print(f"Generated: {path.resolve()} ({path.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
