---
name: word-docs-orchestrator
description: Router and 6-Dim Discovery Gate for Microsoft Word (.docx) and Google Docs pipelines.
---

# word-docs-orchestrator *(v1.1.0 — Experimental)*

Intake, architecture direction, and routing hub for **Microsoft Word (`.docx` / OOXML)** and **Google Docs (`DocumentApp` / Docs API)**.

> **12-Repo Index:** [`OFFICE_ECOSYSTEM_INDEX.md`](../../docs/guides/OFFICE_ECOSYSTEM_INDEX.md)

## STOP & ASK — 6-Dimension Discovery Gate
STOP before drafting templates or code. Confirm in one concise message (skip ONLY on *"use defaults"*):
1. **Platform:** Word Desktop/M365 (`.docx`), Google Docs, or Dual-Platform parity?
2. **Document Type & Volume:** Contract/report/SOP/Mail Merge/batch PDFs, page count & batch size?
3. **Language, Script & Direction:** EN LTR, AR/HE RTL (`<w:bidi/>` / `setRightToLeft`), or bilingual BiDi?
4. **Paper & Layout:** `A4` vs `Letter`, Portrait vs mixed `Section Break` Landscape appendix, TOC needed?
5. **Automation Mode:** Manual Word Styles, `python-docx` / OOXML, Word Mail Merge, or Apps Script / Docs API?
6. **Brand & Output:** Fonts, HEX colors, headers/footers, PDF/A archival, and reviewer/redline rules?

## Routing & Core Guards
- **Word `.docx` / Styles / Mail Merge / `python-docx`** -> `word-docx-openxml-and-styles`.
- **Google Docs / Apps Script / Docs API / Gemini** -> `google-docs-api-and-apps-script`.
- **ALWAYS** use Heading Styles (`Heading 1–3`) + `Section Breaks` + dynamic `PAGE`/`NUMPAGES` fields + zero reversed Arabic strings.
- **Verify:** Open rendered PDF visually (TOC numbers, RTL shaping, `tblHeader`, zero clipped pages).

## References & Templates
- [playbook-and-videos.md](./references/playbook-and-videos.md) — Architecture, MS↔Google parity, limits & verified videos.
- Starters: [`word_rtl_report.py`](../../templates/word_rtl_report.py) · [`google_docs_template.gs`](../../templates/google_docs_template.gs)
