---
name: word-docx-openxml-and-styles
description: Word Styles, Section Breaks, Mail Merge, Arabic RTL bidi XML, and python-docx reports.
---

# word-docx-openxml-and-styles *(v1.1.0 — Experimental)*

Production **ECMA-376 / ISO 29500 `.docx`** engineering: semantic Styles, mixed-orientation Section Breaks, Mail Merge switches, native Arabic RTL XML, and `python-docx` automation.

## When to Use
- Multi-page reports, SOPs, tenders, bilingual contracts, Mail Merge letters, or automated Python `.docx` generators.

## Hard Engineering & Multilingual Guards
- **ALWAYS** style with `Heading 1–3` / `Normal` / `keep_with_next`, insert **`Section Break (Next Page)`** before switching Portrait↔Landscape (unlink `Link to Previous`!), and repeat table headers (`w:tblHeader`).
- **ALWAYS** emit `<w:bidi/>` + `<w:rtl/>` + populated `ascii`/`hAnsi`/`cs`/`eastAsia` fonts (`Segoe UI`/`Arial`) for Arabic — **NEVER** reverse strings (`[::-1]`).
- **ALWAYS** format Word Mail Merge IDs/dates/currencies with `\#` / `\@` switches and lock Excel source IDs as Text (`@`).
- **NEVER** fake headings with bold + size, press `Enter` repeatedly for page breaks, or cage tables in heavy black `All Borders`.
- **Verify:** Update Fields (`Ctrl+A`, `F9`), export PDF, and inspect every page for TOC, headers, borders, and Arabic ligatures.

## References & Template
- [playbook-and-videos.md](./references/playbook-and-videos.md) — OOXML snippets, Mail Merge switches, RTL/BiDi checklist & troubleshooting.
- Starter: [`word_rtl_report.py`](../../templates/word_rtl_report.py)
