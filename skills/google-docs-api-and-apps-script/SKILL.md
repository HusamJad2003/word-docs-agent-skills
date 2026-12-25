---
name: google-docs-api-and-apps-script
description: Google Docs DocumentApp, Docs API batchUpdate, safe template merges, /copy URLs, and PDF export.
---

# google-docs-api-and-apps-script *(v2.0.0)*

Automate **Google Docs** via **Apps Script `DocumentApp`**, **Docs API v1 `batchUpdate`**, safe template cloning, **Sheets/Forms linking**, and **Drive PDF export**.

## When to Use
- Collaborative docs, Sheet-to-Doc batch PDFs, Docs API edits, web embeds, or Word↔Docs round-trips.
- Gemini, Pageless, Smart Chips, Voice Typing, and protection → `word-docs-ai-copilot-and-gemini-workflows`.

## Hard Engineering & RTL Guards
- **ALWAYS** clone master (`makeCopy`) before `{{TOKEN}}` replacement, escape regex metacharacters in `replaceText`, and guard batches with `LockService` + idempotent `PDF_URL`.
- **ALWAYS** read Template/Folder IDs from `ScriptProperties` (zero secrets), stop before the **6-min cap** (`elapsed > 240s`), and call **`doc.saveAndClose()`** before `getAs(MimeType.PDF)`.
- **ALWAYS** apply Docs API `batchUpdate` index edits from **highest `startIndex` to lowest** (UTF-16 code units!), or use `replaceAllText`.
- **ALWAYS** use `sheet.getLastRow()` dynamically, set RTL with `setRightToLeft(true)` + `RIGHT`, and obey limits (**1.02M chars**, **50 MB** import).
- **Patterns:** `/copy` URL for mandatory copies; `Link to spreadsheet`; `Publish to the web` iframe; UK locale switches ruler to `cm`.
- **Verify:** 1-row dry run, zero `{{` remnants, inspect PDF & Arabic shaping.

## Reference & Starter
- [playbook-and-videos.md](./references/playbook-and-videos.md)
- [`google_docs_template.gs`](../../templates/google_docs_template.gs)
