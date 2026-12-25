"""Arabic / RTL / BiDi OOXML validator for Microsoft Word (.docx/.dotx) packages.

Checks Word content XML parts (document, headers, footers, footnotes, endnotes):
- ERROR: Arabic Presentation Forms (U+FB50-U+FDFF, U+FE70-U+FEFF) indicating
  pre-shaped or reversed-string hacks instead of logical Unicode.
- WARNING (ERROR when strict=True):
  * Paragraphs with >=50% RTL letters missing <w:bidi/> (or having bidi="0").
  * Runs containing RTL letters missing <w:rtl/> or <w:rFonts w:cs="..."/>.
  * Bold RTL runs (<w:b/>) missing <w:bCs/>.
  * Tables with >=50% RTL letters missing <w:bidiVisual/>.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable

import lxml.etree

from . import one_line
from .xml_compat import safe_lxml_parse

WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{WORD_NS}}}"

# Standard Arabic, Supplement, Extended-A, Hebrew
_RTL_CHAR_RE = re.compile(r"[\u0590-\u05FF\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")
_ARABIC_CHAR_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")
# Arabic Presentation Forms-A and -B (indicator of reversed/pre-shaped hacks)
_PRESENTATION_FORM_RE = re.compile(r"[\uFB50-\uFDFF\uFE70-\uFEFF]")
_ALPHA_RE = re.compile(r"[A-Za-z\u00C0-\u024F\u0590-\u05FF\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF]")

_TARGET_PATTERNS = (
    "word/document.xml",
    "word/header*.xml",
    "word/footer*.xml",
    "word/footnotes.xml",
    "word/endnotes.xml",
)

_FALSY_VALS = {"0", "false", "off"}


def _is_enabled(elem: lxml.etree._Element | None) -> bool:
    if elem is None:
        return False
    val = elem.get(f"{W}val")
    if val is None:
        return True
    return val.lower() not in _FALSY_VALS


def _iter_target_parts(unpacked_dir: Path) -> Iterable[Path]:
    seen: set[Path] = set()
    for pattern in _TARGET_PATTERNS:
        for path in sorted(unpacked_dir.glob(pattern)):
            if path.is_file() and path not in seen:
                seen.add(path)
                yield path


def _rtl_ratio(text: str) -> float:
    letters = _ALPHA_RE.findall(text)
    if not letters:
        return 0.0
    rtl_count = sum(1 for ch in letters if _RTL_CHAR_RE.match(ch))
    return rtl_count / len(letters)


def _para_text(p_elem: lxml.etree._Element) -> str:
    return "".join(t.text or "" for t in p_elem.iter(f"{W}t"))


def _run_text(r_elem: lxml.etree._Element) -> str:
    return "".join(t.text or "" for t in r_elem.findall(f"{W}t"))


def _has_rtl_style_ancestor(doc_root: lxml.etree._Element, p_elem: lxml.etree._Element) -> bool:
    """Return True if paragraph's direct pPr enables <w:bidi/>."""
    p_pr = p_elem.find(f"{W}pPr")
    if p_pr is None:
        return False
    return _is_enabled(p_pr.find(f"{W}bidi"))


def check_docx_rtl(unpacked_dir: Path) -> tuple[list[str], list[str], dict[str, int]]:
    """Inspect unpacked .docx XML parts for Arabic/RTL OOXML issues.

    Returns ``(errors, warnings, stats)``.
    """
    unpacked_dir = Path(unpacked_dir).resolve()
    errors: list[str] = []
    warnings: list[str] = []
    stats = {
        "parts_scanned": 0,
        "rtl_paragraphs": 0,
        "rtl_runs": 0,
        "rtl_tables": 0,
        "presentation_form_hits": 0,
    }

    for part_path in _iter_target_parts(unpacked_dir):
        rel = part_path.relative_to(unpacked_dir).as_posix()
        try:
            root = safe_lxml_parse(part_path).getroot()
        except Exception as exc:
            errors.append(f"  {rel}: Failed to parse for RTL check: {exc}")
            continue
        stats["parts_scanned"] += 1

        # 1. Presentation forms check on every <w:t> node (hard error)
        for t_elem in root.iter(f"{W}t"):
            text = t_elem.text or ""
            match = _PRESENTATION_FORM_RE.search(text)
            if match:
                stats["presentation_form_hits"] += 1
                sample = one_line(text.strip(), 50)
                errors.append(
                    f"  {rel}:{t_elem.sourceline}: Arabic Presentation Form U+{ord(match.group()):04X} "
                    f"detected (looks like reversed/pre-shaped text hack): {sample!r}. "
                    "Fix: store logical UTF-8 Arabic and apply <w:bidi w:val=\"1\"/> + <w:rtl w:val=\"1\"/>."
                )

        # 2. Paragraph and Run RTL checks
        for p_elem in root.iter(f"{W}p"):
            p_text = _para_text(p_elem)
            if not p_text.strip():
                continue

            ratio = _rtl_ratio(p_text)
            if ratio >= 0.5:
                stats["rtl_paragraphs"] += 1
                if not _has_rtl_style_ancestor(root, p_elem):
                    sample = one_line(p_text.strip(), 45)
                    warnings.append(
                        f"  {rel}:{p_elem.sourceline}: Paragraph is {ratio*100:.0f}% RTL but missing "
                        f"<w:bidi w:val=\"1\"/> in <w:pPr>: {sample!r}"
                    )

            for r_elem in p_elem.findall(f".//{W}r"):
                r_text = _run_text(r_elem)
                if not r_text or not _ARABIC_CHAR_RE.search(r_text):
                    continue
                stats["rtl_runs"] += 1
                r_pr = r_elem.find(f"{W}rPr")
                sample = one_line(r_text.strip(), 35)

                has_rtl = r_pr is not None and _is_enabled(r_pr.find(f"{W}rtl"))
                if not has_rtl:
                    warnings.append(
                        f"  {rel}:{r_elem.sourceline}: Arabic run missing <w:rtl w:val=\"1\"/> "
                        f"in <w:rPr>: {sample!r}"
                    )

                r_fonts = r_pr.find(f"{W}rFonts") if r_pr is not None else None
                cs_font = r_fonts.get(f"{W}cs") if r_fonts is not None else None
                if not cs_font:
                    warnings.append(
                        f"  {rel}:{r_elem.sourceline}: Arabic run missing <w:rFonts w:cs=\"...\"/> "
                        f"complex-script font slot: {sample!r}"
                    )

                is_bold = r_pr is not None and _is_enabled(r_pr.find(f"{W}b"))
                has_bcs = r_pr is not None and _is_enabled(r_pr.find(f"{W}bCs"))
                if is_bold and not has_bcs:
                    warnings.append(
                        f"  {rel}:{r_elem.sourceline}: Bold Arabic run has <w:b/> without <w:bCs/> "
                        f"(bold may drop in Word/LibreOffice): {sample!r}"
                    )

        # 3. Table bidiVisual check
        for tbl_elem in root.iter(f"{W}tbl"):
            tbl_text = "".join(t.text or "" for t in tbl_elem.iter(f"{W}t"))
            if _rtl_ratio(tbl_text) >= 0.5:
                stats["rtl_tables"] += 1
                tbl_pr = tbl_elem.find(f"{W}tblPr")
                has_bidi_visual = tbl_pr is not None and _is_enabled(tbl_pr.find(f"{W}bidiVisual"))
                if not has_bidi_visual:
                    warnings.append(
                        f"  {rel}:{tbl_elem.sourceline}: Arabic table missing <w:bidiVisual/> "
                        "in <w:tblPr> (column 0 will render on the LEFT instead of RIGHT)."
                    )

    return errors, warnings, stats


def validate_docx_rtl(
    unpacked_dir: Path, verbose: bool = False, strict: bool = False
) -> bool:
    """Run Arabic/RTL checks and print findings. Returns True if passing."""
    errors, warnings, stats = check_docx_rtl(unpacked_dir)

    if errors:
        print(f"FAILED - Found {len(errors)} Arabic/RTL OOXML error(s):")
        for msg in errors:
            print(msg)

    if warnings:
        header = "FAILED" if strict else "WARNING"
        print(f"{header} - Found {len(warnings)} Arabic/RTL OOXML warning(s):")
        for msg in warnings[:25]:
            print(msg)
        if len(warnings) > 25:
            print(f"  ... and {len(warnings) - 25} more warning(s)")

    if not errors and not warnings and verbose:
        print(
            "PASSED - Arabic/RTL OOXML checks clean "
            f"(parts={stats['parts_scanned']}, rtl_p={stats['rtl_paragraphs']}, "
            f"rtl_r={stats['rtl_runs']}, rtl_tbl={stats['rtl_tables']})"
        )

    if errors:
        return False
    if strict and warnings:
        return False
    return True
