# AGENTS.md — `word-docs-agent-skills` (`v1.1.0` Experimental)

Standalone dual-platform skills for **Microsoft Word (`.docx`) & Google Docs** (MS 365 + Google Workspace).

- **STOP & ASK FIRST:** Run the 6-Dim Discovery Gate in `skills/word-docs-orchestrator/SKILL.md` before drafting documents or code (skip only on *"use defaults"*).
- **Rules:** ECMA-376 `.docx` Heading Styles + Section Breaks + `<w:bidi/>` Arabic RTL (never reverse strings); Docs `makeCopy` + `saveAndClose()` + `ScriptProperties` (zero secrets).
- **Starters:** `templates/word_rtl_report.py` · `templates/google_docs_template.gs`
- **Ecosystem (12 repos):** `docs/guides/OFFICE_ECOSYSTEM_INDEX.md`
