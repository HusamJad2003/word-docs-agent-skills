---
name: word-docx-openxml-and-styles
description: Word Heading Styles, Section Breaks, booklets, MLA/academic layout, Arabic RTL XML, and python-docx.
---

# word-docx-openxml-and-styles *(v2.0.0)*

Production **ECMA-376 / ISO 29500 `.docx`** engineering: semantic Styles, mixed-orientation Section Breaks, booklets/MLA, Arabic RTL XML, and `python-docx`.

## When to Use
- Reports, SOPs, tenders, bilingual contracts, books/theses (MLA/APA), booklets, or `python-docx` generators.
- Mail Merge/forms/table formulas → `word-mail-merge-forms-and-fields`; XSD/redlining QA → `word-ooxml-redlining-and-qa-toolkit`.

## Hard Engineering & RTL Guards
- **ALWAYS** use named Styles (`Heading 1–3`, `Normal`, `keep_with_next`) — never fake headings with bold + size.
- **ALWAYS** insert **`Section Break (Next Page)`** before Portrait↔Landscape switches and turn OFF **`Link to Previous`** in Headers/Footers.
- **ALWAYS** emit `<w:bidi w:val="1"/>` + `<w:rtl w:val="1"/>` + `<w:bidiVisual/>` + all 4 `w:rFonts` slots (`ascii`/`hAnsi`/`cs`/`eastAsia`) + `<w:bCs/>`/`<w:szCs/>`. **NEVER** reverse strings or emit Presentation Forms (`U+FB50–U+FDFF`, `U+FE70–U+FEFF`).
- **ALWAYS** use `AutoFit`, `<w:tblHeader/>`, `<w:cantSplit/>`, soft horizontal rules, and `Ctrl+Enter` for page breaks.
- **Diagnostics:** Toggle `Show/Hide ¶` to remove stray blank pages; `winword /safe` isolates corrupt add-ins; `Ctrl+F1` restores collapsed Ribbon.
- **Verify:** `Ctrl+A` → `F9`, run `scripts/docx_toolkit/validate.py <out.docx> -v`, inspect PDF.

## Reference & Starter
- [playbook-and-videos.md](./references/playbook-and-videos.md)
- [`word_rtl_report.py`](../../templates/word_rtl_report.py)
