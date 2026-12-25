"""Starter template: generate a clean bilingual LTR/RTL Microsoft Word (.docx) report.

Uses python-docx Styles (no manual bolding), Section Breaks (Portrait/Landscape),
native ECMA-376/OOXML <w:bidi/> & <w:rtl/> flags for Arabic, clean horizontal table
borders (no heavy All Borders cage), dynamic PAGE / NUMPAGES fields, optional
Brand DNA tokens (--brand-json) from scripts/docx_toolkit/brand_dna.py, and
optional aspect-ratio-safe cover/header logo embedding (--logo).

Usage:
    python word_rtl_report.py --lang ar --out report_ar.docx
    python word_rtl_report.py --lang en --out report_en.docx
    python word_rtl_report.py --lang ar --brand-json style_tokens.json --logo logo.png --out report_ar_branded.docx
"""

from __future__ import annotations

import argparse
import json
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


DEFAULT_TOKENS = {
    "brand_name": "",
    "primary_hex": "1B3A5C",
    "secondary_hex": "334155",
    "accent_hex": "0F766E",
    "table_header_bg": "1B3A5C",
    "table_header_text": "FFFFFF",
    "table_zebra_bg": "F8FAFC",
    "callout_bg": "F0FDFA",
    "callout_border": "0F766E",
    "rule_hex": "CBD5E1",
    "body_ink": "0F172A",
    "muted_ink": "475569",
    "geometry_style": "balanced_corporate",
}

_TBL_PR_ORDER = (
    "w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual",
    "w:tblStyleRowBandSize", "w:tblStyleColBandSize", "w:tblW", "w:jc",
    "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd",
    "w:tblLayout", "w:tblCellMar", "w:tblLook", "w:tblCaption",
    "w:tblDescription", "w:tblPrChange",
)

_SECT_PR_ORDER = (
    "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr",
    "w:type", "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders", "w:lnNumType",
    "w:pgNumType", "w:cols", "w:formProt", "w:vAlign", "w:noEndnote",
    "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid",
    "w:printerSettings", "w:sectPrChange",
)

_P_PR_ORDER = (
    "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr",
    "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd",
    "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap",
    "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN",
    "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind",
    "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc",
    "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl",
    "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr",
)

_R_PR_ORDER = (
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps",
    "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow",
    "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish",
    "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position",
    "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
    "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
)


def _insert_in_order(parent, element, order: Sequence[str]) -> None:
    """Insert child element at its ISO/IEC 29500-4 XSD sequence position."""
    rank = {qn(tag): idx for idx, tag in enumerate(order)}
    target_rank = rank.get(element.tag, len(order))
    for idx, child in enumerate(list(parent)):
        if rank.get(child.tag, len(order)) > target_rank:
            parent.insert(idx, element)
            return
    parent.append(element)


def load_brand_tokens(brand_json: Path | None) -> dict[str, str]:
    """Load Brand DNA style tokens from either style_tokens.json or brand_dna.json."""
    tokens = dict(DEFAULT_TOKENS)
    if brand_json is None:
        return tokens
    raw = json.loads(brand_json.read_text(encoding="utf-8"))
    source = raw.get("style_tokens", raw) if isinstance(raw, dict) else {}
    for key in DEFAULT_TOKENS:
        val = source.get(key)
        if isinstance(val, str) and val.strip():
            tokens[key] = val.strip().lstrip("#") if key.endswith(("hex", "bg", "text", "border", "ink")) else val.strip()
    return tokens


def set_para_bidi(paragraph, is_rtl: bool) -> None:
    """Set paragraph-level OOXML <w:bidi/> and alignment cleanly (never reverse strings)."""
    p_pr = paragraph._p.get_or_add_pPr()
    for existing in p_pr.findall(qn("w:bidi")):
        p_pr.remove(existing)
    if is_rtl:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        _insert_in_order(p_pr, bidi, _P_PR_ORDER)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT


def set_run_fonts(run, font_name: str, is_rtl: bool, lang_code: str = "ar-SA") -> None:
    """Populate all 4 font slots, complex-script bold, and BCP-47 lang tag in XSD order."""
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        _insert_in_order(r_pr, r_fonts, _R_PR_ORDER)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)

    for existing in r_pr.findall(qn("w:rtl")):
        r_pr.remove(existing)
    for existing in r_pr.findall(qn("w:bCs")):
        r_pr.remove(existing)

    if is_rtl:
        if run.bold:
            _insert_in_order(r_pr, OxmlElement("w:bCs"), _R_PR_ORDER)
        rtl = OxmlElement("w:rtl")
        rtl.set(qn("w:val"), "1")
        _insert_in_order(r_pr, rtl, _R_PR_ORDER)

    lang = r_pr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        _insert_in_order(r_pr, lang, _R_PR_ORDER)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:bidi"), lang_code)


def set_section_bidi(section, is_rtl: bool) -> None:
    sect_pr = section._sectPr
    for existing in sect_pr.findall(qn("w:bidi")):
        sect_pr.remove(existing)
    if is_rtl:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        _insert_in_order(sect_pr, bidi, _SECT_PR_ORDER)


def set_table_rtl_and_borders(table, is_rtl: bool, tokens: dict[str, str]) -> None:
    """Apply clean horizontal rules only (zero heavy box grid) and optional RTL flow."""
    tbl_pr = table._tbl.tblPr
    for existing in tbl_pr.findall(qn("w:bidiVisual")):
        tbl_pr.remove(existing)
    if is_rtl:
        _insert_in_order(tbl_pr, OxmlElement("w:bidiVisual"), _TBL_PR_ORDER)

    borders = tbl_pr.find(qn("w:tblBorders"))
    if borders is not None:
        tbl_pr.remove(borders)
    borders = OxmlElement("w:tblBorders")
    for side, val, color, sz in (
        ("top", "single", tokens["table_header_bg"], "12"),
        ("left", "none", "auto", "0"),
        ("bottom", "single", tokens["table_header_bg"], "12"),
        ("right", "none", "auto", "0"),
        ("insideH", "single", tokens["rule_hex"], "4"),
        ("insideV", "none", "auto", "0"),
    ):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    _insert_in_order(tbl_pr, borders, _TBL_PR_ORDER)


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
    for side, val in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tc_pr.append(mar)


def add_callout_paragraph(
    doc: Document,
    text: str,
    font_name: str,
    is_rtl: bool,
    tokens: dict[str, str],
) -> None:
    """Add a Brand-DNA shaded callout with side accent rule (right for RTL, left for LTR)."""
    p = doc.add_paragraph()
    set_para_bidi(p, is_rtl)
    p_pr = p._p.get_or_add_pPr()

    p_bdr = OxmlElement("w:pBdr")
    side = "right" if is_rtl else "left"
    bdr_el = OxmlElement(f"w:{side}")
    bdr_el.set(qn("w:val"), "single")
    bdr_el.set(qn("w:sz"), "24")  # 3 pt accent bar
    bdr_el.set(qn("w:space"), "10")
    bdr_el.set(qn("w:color"), tokens["callout_border"])
    p_bdr.append(bdr_el)
    _insert_in_order(p_pr, p_bdr, _P_PR_ORDER)

    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), tokens["callout_bg"])
    _insert_in_order(p_pr, shd, _P_PR_ORDER)

    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "160")
    ind.set(qn("w:right"), "160")
    _insert_in_order(p_pr, ind, _P_PR_ORDER)

    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(10)
    run = p.add_run(text)
    run.font.size = Pt(9.5)
    run.font.color.rgb = RGBColor.from_string(tokens["body_ink"])
    has_ar = any("\u0600" <= ch <= "\u06FF" for ch in text)
    set_run_fonts(run, font_name, is_rtl and has_ar)


def add_cover_banner(
    doc: Document,
    title: str,
    subtitle: str,
    font_name: str,
    is_rtl: bool,
    tokens: dict[str, str],
    logo_path: Path | None = None,
) -> None:
    """Add a clean Brand-DNA cover banner (zero generic Word blue)."""
    if logo_path is not None and logo_path.is_file():
        lp = doc.add_paragraph()
        set_para_bidi(lp, is_rtl)
        lp.paragraph_format.space_after = Pt(8)
        run_img = lp.add_run()
        run_img.add_picture(str(logo_path), width=Inches(1.6))

    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    banner.autofit = True
    tbl_pr = banner._tbl.tblPr
    if is_rtl:
        _insert_in_order(tbl_pr, OxmlElement("w:bidiVisual"), _TBL_PR_ORDER)

    cell = banner.cell(0, 0)
    shade_cell(cell, tokens["table_header_bg"])
    set_cell_padding(cell, top=180, bottom=180, left=220, right=220)

    p_title = cell.paragraphs[0]
    p_title.style = doc.styles["Heading 1"]
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    set_para_bidi(p_title, is_rtl)
    rt = p_title.add_run(title)
    rt.bold = True
    rt.font.size = Pt(17)
    rt.font.color.rgb = RGBColor.from_string(tokens["table_header_text"])
    set_run_fonts(rt, font_name, is_rtl)

    p_sub = cell.add_paragraph()
    p_sub.paragraph_format.space_before = Pt(0)
    p_sub.paragraph_format.space_after = Pt(0)
    set_para_bidi(p_sub, is_rtl)
    rs = p_sub.add_run(subtitle)
    rs.font.size = Pt(9.5)
    rs.font.color.rgb = RGBColor.from_string(tokens["table_header_text"])
    set_run_fonts(rs, font_name, is_rtl)


def add_page_number_field(
    paragraph,
    prefix: str,
    separator: str,
    font_name: str,
    is_rtl: bool,
    tokens: dict[str, str],
) -> None:
    """Insert dynamic OOXML PAGE / NUMPAGES fields (never hardcode page numbers)."""
    r1 = paragraph.add_run(prefix)
    set_run_fonts(r1, font_name, is_rtl)
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGBColor.from_string(tokens["muted_ink"])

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
        run.font.color.rgb = RGBColor.from_string(tokens["muted_ink"])
        run._r.append(begin)
        run._r.append(instr)
        run._r.append(end)
        if sep_after:
            r_sep = paragraph.add_run(sep_after)
            set_run_fonts(r_sep, font_name, is_rtl)
            r_sep.font.size = Pt(8.5)
            r_sep.font.color.rgb = RGBColor.from_string(tokens["muted_ink"])


def add_styled_table(
    doc: Document,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    font_name: str,
    is_rtl: bool,
    tokens: dict[str, str],
) -> None:
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = True
    set_table_rtl_and_borders(table, is_rtl, tokens)

    hdr_row = table.rows[0]
    tr_pr = hdr_row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))
    for idx, label in enumerate(headers):
        cell = hdr_row.cells[idx]
        shade_cell(cell, tokens["table_header_bg"])
        set_cell_padding(cell, top=100, bottom=100, left=120, right=120)
        p = cell.paragraphs[0]
        set_para_bidi(p, is_rtl)
        run = p.add_run(label)
        run.bold = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor.from_string(tokens["table_header_text"])
        set_run_fonts(run, font_name, is_rtl)

    for r_idx, values in enumerate(rows):
        row = table.rows[r_idx + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        bg = tokens["table_zebra_bg"] if r_idx % 2 == 1 else None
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
            run.font.color.rgb = RGBColor.from_string(tokens["body_ink"])
            has_ar = any("\u0600" <= ch <= "\u06FF" for ch in text)
            set_run_fonts(run, font_name, is_rtl and has_ar)


def configure_styles(doc: Document, font_name: str, tokens: dict[str, str]) -> None:
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = RGBColor.from_string(tokens["body_ink"])
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.25
    normal.paragraph_format.widow_control = True

    for style_name, size, color in (
        ("Heading 1", 16, tokens["primary_hex"]),
        ("Heading 2", 12.5, tokens["accent_hex"]),
        ("Heading 3", 11, tokens["secondary_hex"]),
    ):
        st = doc.styles[style_name]
        st.font.name = font_name
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(14)
        st.paragraph_format.space_after = Pt(4)
        st.paragraph_format.keep_with_next = True


def build_report(
    lang: str,
    output_path: Path,
    paper: str = "A4",
    brand_json: Path | None = None,
    logo_path: Path | None = None,
) -> Path:
    is_rtl = lang.lower().startswith("ar")
    font_name = "Segoe UI"
    tokens = load_brand_tokens(brand_json)
    brand_label = tokens.get("brand_name") or ("نموذج تنفيذي" if is_rtl else "Executive Template")

    doc = Document()
    settings_el = doc.settings.element
    zoom_el = settings_el.find(qn("w:zoom"))
    if zoom_el is not None and zoom_el.get(qn("w:percent")) is None:
        zoom_el.set(qn("w:percent"), "100")
    configure_styles(doc, font_name, tokens)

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
        f"تقرير تنفيذي — {brand_label}"
        if is_rtl
        else f"Executive Report — {brand_label}"
    )
    hr.font.size = Pt(8.5)
    hr.font.color.rgb = RGBColor.from_string(tokens["muted_ink"])
    set_run_fonts(hr, font_name, is_rtl)

    ftr_p = sec.footer.paragraphs[0]
    set_para_bidi(ftr_p, is_rtl)
    if is_rtl:
        add_page_number_field(ftr_p, "صفحة ", " من ", font_name, True, tokens)
    else:
        add_page_number_field(ftr_p, "Page ", " of ", font_name, False, tokens)

    title_text = (
        "التقرير التنفيذي للعمليات الربع سنوية"
        if is_rtl
        else "Quarterly Operations Executive Report"
    )
    subtitle_text = (
        f"{brand_label}  |  التاريخ: {date.today().isoformat()}  |  الإصدار: v2.1.0"
        if is_rtl
        else f"{brand_label}  |  Date: {date.today().isoformat()}  |  Version: v2.1.0"
    )

    if brand_json is not None or logo_path is not None:
        add_cover_banner(doc, title_text, subtitle_text, font_name, is_rtl, tokens, logo_path)
    else:
        h1 = doc.add_heading(level=1)
        set_para_bidi(h1, is_rtl)
        tr = h1.add_run(title_text)
        tr.bold = True
        set_run_fonts(tr, font_name, is_rtl)

        meta = doc.add_paragraph()
        set_para_bidi(meta, is_rtl)
        mr = meta.add_run(subtitle_text)
        mr.font.size = Pt(9.5)
        mr.font.color.rgb = RGBColor.from_string(tokens["muted_ink"])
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

    callout_text = (
        "الخلاصة التنفيذية: جرى ضبط الألوان والتباين وفق هوية العلامة التجارية ومعيار الوصول WCAG AA."
        if is_rtl
        else "Key Takeaway: Palette hierarchy, callout rules, and table headers follow WCAG AA contrast verification."
    )
    add_callout_paragraph(doc, callout_text, font_name, is_rtl, tokens)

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
    add_styled_table(doc, headers, rows, font_name, is_rtl, tokens)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate a clean Brand-DNA-aware LTR/RTL Word report.")
    parser.add_argument("--lang", choices=("en", "ar"), default="en")
    parser.add_argument("--paper", choices=("A4", "Letter"), default="A4")
    parser.add_argument("--brand-json", type=Path, default=None, help="Optional style_tokens.json or brand_dna.json from brand_dna.py")
    parser.add_argument("--logo", type=Path, default=None, help="Optional client logo image to embed in the cover banner")
    parser.add_argument("--out", type=Path, default=Path("sample_report.docx"))
    args = parser.parse_args()
    path = build_report(args.lang, args.out, args.paper, brand_json=args.brand_json, logo_path=args.logo)
    print(f"Generated: {path.resolve()} ({path.stat().st_size} bytes)")


if __name__ == "__main__":
    main()
