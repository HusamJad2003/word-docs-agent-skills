# AGENTS.md — `word-docs-agent-skills` (`v1.0.0` Experimental)

Standalone dual-platform skills for **Microsoft Word & Google Docs** (works on BOTH Microsoft 365 & Google Workspace!).

- Rules: ECMA-376 / ISO 29500 (OOXML) governs `.docx`. Always use Heading Styles (never manual bolding), Section Breaks for Portrait/Landscape, `python-docx` for automated Word reports, and `DocumentApp`/Docs API for Google Docs. Arabic RTL: `bidi` XML + `Segoe UI`/`Arial`.
- Full 12-repo ecosystem: `docs/guides/OFFICE_ECOSYSTEM_INDEX.md`
