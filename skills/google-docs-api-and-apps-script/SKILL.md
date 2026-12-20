---
name: google-docs-api-and-apps-script
description: Google Docs DocumentApp, Docs API batchUpdate, template merges, Gemini, and PDF export.
---

# google-docs-api-and-apps-script *(v1.1.0 — Experimental)*

Automate **Google Docs** via **Apps Script `DocumentApp`**, **Docs API `batchUpdate`**, safe template cloning, **Gemini Workspace drafting**, and **Drive PDF export**.

## When to Use
- Collaborative docs, Sheet-to-Doc invoice/certificate batch merges, Docs API structural edits, or Word→Docs migrations.

## Hard Engineering & Multilingual Guards
- **ALWAYS** clone the master template (`makeCopy`) before replacing `{{TOKEN}}` placeholders, escape regex metacharacters in `replaceText`, and guard batch loops with `LockService` + idempotent `PDF_URL` checks.
- **ALWAYS** read Template/Folder IDs from `ScriptProperties` (zero hardcoded secrets/IDs), stop before the **6-minute Apps Script limit** (chunked trigger), and call `doc.saveAndClose()` **before** `getAs(MimeType.PDF)`.
- **ALWAYS** respect Google Docs limits (1.02M chars text max, 50 MB convert cap) and set RTL paragraph direction explicitly without string reversal.
- **NEVER** mutate the master template directly or expect `DocumentApp` to reproduce Word `Track Changes` fidelity.
- **Verify:** Run a 1-row dry run, confirm `{{` remnants = `0`, inspect exported PDF formatting & Arabic shaping.

## References & Template
- [playbook-and-videos.md](./references/playbook-and-videos.md) — Docs API vs `DocumentApp`, quotas, Word↔Docs parity & troubleshooting.
- Starter: [`google_docs_template.gs`](../../templates/google_docs_template.gs)
