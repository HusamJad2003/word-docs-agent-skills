---
name: word-docs-orchestrator
description: Router & 10-Dim Discovery Gate for Microsoft Word (.docx) and Google Docs (Docs API / Apps Script / Gemini).
---

# word-docs-orchestrator *(v1.0.0 — Experimental)*

Router & 10-Dim Discovery Gate for Microsoft Word (.docx) and Google Docs (Docs API / Apps Script / Gemini).

## Core Dual-Platform Rules (Microsoft ↔ Google)
ECMA-376 / ISO 29500 (OOXML) governs `.docx`. Always use Heading Styles (never manual bolding), Section Breaks for Portrait/Landscape, `python-docx` for automated Word reports, and `DocumentApp`/Docs API for Google Docs. Arabic RTL: `bidi` XML + `Segoe UI`/`Arial`.

## Official References & Siblings
- [playbook-and-videos.md](./references/playbook-and-videos.md)
- Ecosystem Index: [`../../docs/guides/OFFICE_ECOSYSTEM_INDEX.md`](../../docs/guides/OFFICE_ECOSYSTEM_INDEX.md)
