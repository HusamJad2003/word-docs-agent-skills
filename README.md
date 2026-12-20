# Microsoft Word & Google Docs — Agent Skills (`v1.0.0` Experimental)

> **Dual-Platform Standalone Repo (`v1.0.0` — Experimental / Preview):** Built to work seamlessly across **BOTH Microsoft 365 AND Google Workspace** — distilled from **`138` verified YouTube videos (`65` EN / `73` AR)** via `YouTube Data API v3` (metadata & chapters only).

## Skills (`3`)
| # | Skill | Purpose |
| :-: | :--- | :--- |
| 1 | [`word-docs-orchestrator`](skills/word-docs-orchestrator/SKILL.md) | Router & 10-Dim Discovery Gate for Microsoft Word (.docx) and Google Docs (Docs API / Apps Script / Gemini). |
| 2 | [`word-docx-openxml-and-styles`](skills/word-docx-openxml-and-styles/SKILL.md) | Word Styles (Heading 1-3), Section Breaks, Mail Merge, Arabic RTL bidi XML & python-openxml/python-docx. |
| 3 | [`google-docs-api-and-apps-script`](skills/google-docs-api-and-apps-script/SKILL.md) | Google Docs DocumentApp, Docs API batchUpdate, templates, Gemini drafting & Drive PDF export. |

## Core Rules & OSS References
ECMA-376 / ISO 29500 (OOXML) governs `.docx`. Always use Heading Styles (never manual bolding), Section Breaks for Portrait/Landscape, `python-docx` for automated Word reports, and `DocumentApp`/Docs API for Google Docs. Arabic RTL: `bidi` XML + `Segoe UI`/`Arial`.

**OSS & Official:** `python-openxml/python-docx` · `googleworkspace/apps-script-samples`

## Connected 12-Repo Office Ecosystem
See [`docs/guides/OFFICE_ECOSYSTEM_INDEX.md`](docs/guides/OFFICE_ECOSYSTEM_INDEX.md) — links to **Excel/Sheets (`28`)**, **PowerPoint/Slides (`27`)**, **Access/SharePoint (`12`)**, plus all 9 standalone dual-platform repos!

## Install (`-Lean`)
```powershell
git clone https://github.com/HusamJad2003/word-docs-agent-skills.git
cd word-docs-agent-skills
.\scripts\install-skills.ps1 -Lean -Force
```

## Research Catalog
- [`data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv`](data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv) (`138` videos)

MIT License © 2026 **Husam Jad** · `husam.jad@outlook.com`

> **Guide PDF (EN + AR RTL):** [`docs/word-docs-agent-skills_Guide.pdf`](docs/word-docs-agent-skills_Guide.pdf)
