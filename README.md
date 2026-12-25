# Microsoft Word & Google Docs — Agent Skills (`v2.1.0` Production)

> **Dual-Platform Standalone Repo (`v2.1.0` — Production):** **`6` ultra-lean agent skills**, **Brand DNA logo-to-Word token extractor**, context-adaptive architecture (5 executive questions + 5 enterprise archetypes), distilled DocxNotebook playbook (**`678` sources** across 3 playbook parts; **`817/825` ready in DB = `99.0%`**), **`138` verified YouTube videos (`65` EN / `73` AR)**, syntax-verified templates, and a cross-platform Python 3.14+ **OOXML XSD / Tracked-Changes Redlining / Arabic RTL QA toolkit** (`scripts/docx_toolkit/`).

> **Guides:** [`docs/DOCXNOTEBOOK_DISTILLED_PLAYBOOK.md`](docs/DOCXNOTEBOOK_DISTILLED_PLAYBOOK.md) · [`docs/word-docs-agent-skills_Guide.pdf`](docs/word-docs-agent-skills_Guide.pdf)

## What's New in `v2.1.0`
- **Brand DNA Engine (`scripts/docx_toolkit/brand_dna.py`):** Extracts client logo palette, monochrome/dark/light polarity, geometry heuristic, and **WCAG AA `>= 4.5:1`-verified** Word `style_tokens.json` + `brand_dna.json` (Pillow + NumPy, pure-Pillow fallback).
- **Branded Bilingual Template (`templates/word_rtl_report.py`):** Added backward-compatible `--brand-json` and `--logo` flags driving Heading 1/2/3, Cover Banner, Table Header fill/ink, Zebra tint, Callout accent bar, and aspect-ratio-safe logo placement — passing `validate.py --strict-rtl` (`16/16` XSD valid).
- **Executive Discovery Overhaul:** Replaced generic 6-Dim form questions with **1-line Silent Auto-Inference + 5 High-Impact Executive Document Questions + 5-Archetype Context Adaptation Matrix + Visual Polish Gate** (zero blind Word blue!).

## Skills (`6`)
| # | Skill | Purpose |
| :-: | :--- | :--- |
| 1 | [`word-docs-orchestrator`](skills/word-docs-orchestrator/SKILL.md) | Brand DNA, 5 high-impact executive questions, context matrix & router for all 6 skills. |
| 2 | [`word-docx-openxml-and-styles`](skills/word-docx-openxml-and-styles/SKILL.md) | Heading Styles, Section Breaks, booklets, MLA/academic layout, `<w:bidi/>` RTL XML & `python-docx`. |
| 3 | [`word-mail-merge-forms-and-fields`](skills/word-mail-merge-forms-and-fields/SKILL.md) | Excel→Word Mail Merge, `{ INCLUDEPICTURE }`, `{ IF }`, Content Controls, `=SUM(ABOVE)`, pagination. |
| 4 | [`google-docs-api-and-apps-script`](skills/google-docs-api-and-apps-script/SKILL.md) | `DocumentApp`, Docs API `batchUpdate`, `/copy` links, `makeCopy` merges & Drive PDF export. |
| 5 | [`word-docs-ai-copilot-and-gemini-workflows`](skills/word-docs-ai-copilot-and-gemini-workflows/SKILL.md) | Word Copilot, Google Docs Gemini, Pageless mode, Smart Chips, Voice Typing & protection governance. |
| 6 | [`word-ooxml-redlining-and-qa-toolkit`](skills/word-ooxml-redlining-and-qa-toolkit/SKILL.md) | Executable `scripts/docx_toolkit/` CLI for Brand DNA, XSD, redlining & Arabic RTL QA. |

## Executable OOXML & Brand DNA Toolkit (`scripts/docx_toolkit/`)
Cross-platform (Windows PowerShell + Linux/macOS), Python 3.14+ portable (`defusedxml` used when installed; safe stdlib XXE guard otherwise).

```powershell
# Optional: install defusedxml alongside lxml, python-docx, and Pillow
pip install -r scripts/docx_toolkit/requirements.txt

# 1. Extract Brand DNA & WCAG AA Word style tokens from a client logo
python scripts/docx_toolkit/brand_dna.py logo.png --name "Client" --out-dna brand_dna.json --out-styles style_tokens.json

# 2. Generate a branded bilingual EN/AR report passing strict XSD + RTL QA
python templates/word_rtl_report.py --lang ar --brand-json style_tokens.json --logo logo.png --out report_ar.docx

# 3. Safe unpack / atomic repack (no folder entries, ZIP_STORED [Content_Types].xml)
python scripts/docx_toolkit/unpack.py input.docx work_dir
python scripts/docx_toolkit/pack.py work_dir output.docx --validate

# 4. Full XSD + Package + Redlining + Auto-Repair + Strict Arabic RTL validation
python scripts/docx_toolkit/validate.py report_ar.docx --strict-rtl -v
python scripts/docx_toolkit/validate.py output.docx --original input.docx --author "Reviewer" -v
python scripts/docx_toolkit/validate.py output.docx --auto-repair --strict-rtl -v
```

## Starter Templates (`templates/`)
| Template | Runtime | Verified Check | Purpose |
| :--- | :--- | :--- | :--- |
| [`templates/word_rtl_report.py`](templates/word_rtl_report.py) | Python (`python-docx`) | `py_compile` + `validate.py --strict-rtl -v` | Brand-DNA Styles, Logo Banner, Portrait/Landscape Section Break, `<w:bidi/>` RTL, Callout, `tblHeader` & `PAGE/NUMPAGES` fields. |
| [`templates/google_docs_template.gs`](templates/google_docs_template.gs) | Google Apps Script V8 | `node` `vm.Script` | `makeCopy` `{{TOKEN}}` replacement, regex escaping, `LockService`, RTL option & PDF export. |

## Connected 12-Repo Office Ecosystem
See [`docs/guides/OFFICE_ECOSYSTEM_INDEX.md`](docs/guides/OFFICE_ECOSYSTEM_INDEX.md) — links to **Excel/Sheets (`28`)**, **PowerPoint/Slides (`28`)**, **Access/SharePoint (`12`)**, and all 9 sibling dual-platform repos.

## Install (`-Lean`)
```powershell
git clone https://github.com/HusamJad2003/word-docs-agent-skills.git
cd word-docs-agent-skills
.\scripts\install-skills.ps1 -Lean -Force
```

## Research Catalog & Attribution
- [`data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv`](data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv) (`138` videos: `65` EN / `73` AR)
- [`docs/DOCXNOTEBOOK_DISTILLED_PLAYBOOK.md`](docs/DOCXNOTEBOOK_DISTILLED_PLAYBOOK.md) (`678` playbook sources across 3 parts; `817/825` ready in DocxNotebook DB = `99.0%`)
- [`NOTICE`](NOTICE) — Third-party Apache-2.0 & ISO/IEC 29500-4:2016 attributions

MIT License © 2026 **Husam Jad** · `husam.jad@outlook.com`
