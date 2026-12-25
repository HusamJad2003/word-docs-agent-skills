# AGENTS.md — `word-docs-agent-skills` (`v2.1.0` Production)

Standalone dual-platform skills for **Microsoft Word (`.docx`) & Google Docs** (MS 365 + Google Workspace) — **6 ultra-lean skills + Brand DNA Engine + executable `scripts/docx_toolkit/`**.

- **BRAND DNA & 5 QUESTIONS FIRST:** Run Silent Auto-Inference (1 line) + Brand Logo Inspection (`read_file` + `scripts/docx_toolkit/brand_dna.py`) + 5 High-Impact Executive Questions in `skills/word-docs-orchestrator/SKILL.md` before drafting (skip only on *"use defaults"*).
- **Skill Routing:** `word-docx-openxml-and-styles` (Styles/Sections/RTL/Booklets/MLA) · `word-mail-merge-forms-and-fields` (Mail Merge/`INCLUDEPICTURE`/Content Controls/Table `=SUM`) · `google-docs-api-and-apps-script` (`DocumentApp`/Docs API/`/copy`/PDF) · `word-docs-ai-copilot-and-gemini-workflows` (Copilot/Gemini/Pageless/Smart Chips/Voice/Protection) · `word-ooxml-redlining-and-qa-toolkit` (`brand_dna.py` + `scripts/docx_toolkit/`).
- **Hard Rules:** Zero blind Word blue; WCAG AA `>=4.5:1`; ECMA-376 `.docx` Heading Styles + Section Breaks + `<w:bidi/>`/`<w:rtl/>`/`<w:bidiVisual/>`/`w:cs`/`<w:bCs/>` Arabic RTL (never reverse strings or emit Presentation Forms); never edit inside another author's `<w:ins>`/`<w:del>`; Docs `makeCopy` + `saveAndClose()` + `ScriptProperties` (zero secrets).
- **Mandatory QA Gate:** `python scripts/docx_toolkit/validate.py <file.docx> --strict-rtl -v` (add `--original orig.docx --author "Name"` for redlining).
- **Docs & Starters:** `docs/DOCXNOTEBOOK_DISTILLED_PLAYBOOK.md` · `templates/word_rtl_report.py` (`--brand-json`, `--logo`) · `templates/google_docs_template.gs` · `NOTICE`.
- **Ecosystem (12 repos):** `docs/guides/OFFICE_ECOSYSTEM_INDEX.md`.
