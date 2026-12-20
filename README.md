# Microsoft Word & Google Docs — Agent Skills (`v1.1.0` Experimental)

> **Dual-Platform Standalone Repo (`v1.1.0` — Experimental / Preview):** Production-grade playbooks, RTL/BiDi engineering, official limits, parity matrices, and syntax-verified starter code across **Microsoft Word (`.docx` / OOXML)** and **Google Docs (`DocumentApp` / Docs API)** — distilled from **`138` verified YouTube videos (`65` EN / `73` AR)**.

> **Guide PDF (EN + AR RTL):** [`docs/word-docs-agent-skills_Guide.pdf`](docs/word-docs-agent-skills_Guide.pdf)

## What's New in `v1.1.0`
- Added **STOP & ASK 6-Dimension Discovery Gate** inside `word-docs-orchestrator`.
- Expanded all 3 `references/playbook-and-videos.md` guides (`>= 5.8 KB` each) with MS↔Google parity, official limits, Arabic RTL/BiDi OOXML XML, Mail Merge switches, and troubleshooting tables.
- Added 2 syntax-verified starter templates under `templates/` (zero hardcoded secrets).

## Skills (`3`)
| # | Skill | Purpose |
| :-: | :--- | :--- |
| 1 | [`word-docs-orchestrator`](skills/word-docs-orchestrator/SKILL.md) | Router + 6-Dim Discovery Gate for Word & Google Docs. |
| 2 | [`word-docx-openxml-and-styles`](skills/word-docx-openxml-and-styles/SKILL.md) | Heading Styles, Section Breaks, Mail Merge switches, `<w:bidi/>` RTL XML & `python-docx`. |
| 3 | [`google-docs-api-and-apps-script`](skills/google-docs-api-and-apps-script/SKILL.md) | `DocumentApp`, Docs API `batchUpdate`, safe template merges, Gemini & Drive PDF export. |

## Starter Templates (`templates/`)
| Template | Runtime | Verified Check | Purpose |
| :--- | :--- | :--- | :--- |
| [`templates/word_rtl_report.py`](templates/word_rtl_report.py) | Python (`python-docx`) | `py_compile` + generated EN/AR `.docx` | Styles, Portrait/Landscape Section Break, `<w:bidi/>` RTL, `tblHeader` & `PAGE/NUMPAGES` fields. |
| [`templates/google_docs_template.gs`](templates/google_docs_template.gs) | Google Apps Script V8 | `node` `vm.Script` | `makeCopy` `{{TOKEN}}` replacement, regex escaping, `LockService`, RTL option & PDF export. |

## Core Rules & OSS References
ECMA-376 / ISO 29500 (OOXML) governs `.docx`. Always use Heading Styles (never manual bolding), Section Breaks for Portrait/Landscape, `python-docx` for headless Word reports, and `DocumentApp`/Docs API with `ScriptProperties` for Google Docs. Arabic RTL uses `<w:bidi/>`/`setRightToLeft` — never string reversal.

**OSS & Official:** `python-openxml/python-docx` · `googleworkspace/apps-script-samples`

## Connected 12-Repo Office Ecosystem
See [`docs/guides/OFFICE_ECOSYSTEM_INDEX.md`](docs/guides/OFFICE_ECOSYSTEM_INDEX.md) — links to **Excel/Sheets (`28`)**, **PowerPoint/Slides (`27`)**, **Access/SharePoint (`12`)**, plus all 9 standalone dual-platform repos.

## Install (`-Lean`)
```powershell
git clone https://github.com/HusamJad2003/word-docs-agent-skills.git
cd word-docs-agent-skills
.\scripts\install-skills.ps1 -Lean -Force
```

## Research Catalog
- [`data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv`](data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv) (`138` videos)

MIT License © 2026 **Husam Jad** · `husam.jad@outlook.com`
