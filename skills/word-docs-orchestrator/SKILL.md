---
name: word-docs-orchestrator
description: Brand DNA, 5 high-impact discovery questions, and router for 6 Word (.docx) & Google Docs skills.
---

# word-docs-orchestrator *(v2.1.0)*

Context-adaptive architecture & routing hub for **Microsoft Word (`.docx`)** and **Google Docs (`DocumentApp`/Docs API)**.
> [Ecosystem](../../docs/guides/OFFICE_ECOSYSTEM_INDEX.md) · [Playbook](../../docs/DOCXNOTEBOOK_DISTILLED_PLAYBOOK.md)

## Step 0 — Silent Auto-Inference (Confirm in 1 Line)
Infer language, LTR/RTL (`<w:bidi/>`/`setRightToLeft`), paper (`A4` default / `Letter` US), WCAG AA (`>=4.5:1`), and safe fonts. Never waste questions on them.

## Step 1 — 5 High-Impact Executive Questions
STOP before drafting (skip ONLY on *"use defaults"*):
1. **Decision & Skepticism:** What decision must this document trigger, and what is the reader's #1 objection?
2. **Brand Logo & Identity:** Share logo/assets to inspect visually (`read_file`) + run `scripts/docx_toolkit/brand_dna.py` → `style_tokens.json` (zero blind Word blue!).
3. **Register & Authority:** Board Report, Legal Contract, Technical Tender (RFP), SOP Manual, or Academic Thesis?
4. **Real Evidence Assets:** Verified tables, charts, appendices, Excel/Sheets sources (zero invented numbers!).
5. **Redline, Governance & Print:** Track Changes `--author`, anti-copy/password, Booklet/`A4`/`Letter`, PDF/A archival?

## Route All 6 Skills
- Styles, Sections, RTL XML, `python-docx`, Booklets/MLA → `word-docx-openxml-and-styles`
- Mail Merge, `INCLUDEPICTURE`, `IF`, Content Controls, `=SUM` → `word-mail-merge-forms-and-fields`
- `DocumentApp`, Docs API `batchUpdate`, `/copy`, PDF export → `google-docs-api-and-apps-script`
- Copilot, Gemini, Pageless, Smart Chips, Dictate, Protection → `word-docs-ai-copilot-and-gemini-workflows`
- Brand DNA, Unpack/Pack, XSD, Redlining, Arabic RTL QA → `word-ooxml-redlining-and-qa-toolkit`

## Mandatory Craft & QA Gate
Zero default Word blue tables, clean cover hierarchy, Widow/Orphan + `keep_with_next`, `validate.py <out.docx> --strict-rtl -v`, and page-by-page PDF inspection.

## References & Starters
- [playbook-and-videos.md](./references/playbook-and-videos.md) — Context Adaptation Matrix, Visual Polish Gate & videos.
- [`word_rtl_report.py`](../../templates/word_rtl_report.py) · [`google_docs_template.gs`](../../templates/google_docs_template.gs)
