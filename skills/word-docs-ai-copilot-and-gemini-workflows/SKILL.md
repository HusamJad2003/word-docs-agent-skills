---
name: word-docs-ai-copilot-and-gemini-workflows
description: Word Copilot, Google Docs Gemini side panel, Pageless mode, Smart Chips, Voice Typing, and protection.
---

# word-docs-ai-copilot-and-gemini-workflows *(v2.0.0 — Production)*

Production workflows for **Word Copilot**, **Google Docs Gemini**, **Pageless mode**, **Smart Chips**, **Voice Typing / Dictate**, **Version History**, and **anti-copy/download/print governance**.

## When to Use
- AI-assisted drafting, rewriting, summarization, image generation, wide collaborative specs (Pageless), voice dictation, eSignature blocks, or read-only distribution governance.

## Hard Engineering & Governance Guards
- **ALWAYS** human-verify every number, legal clause, formula, date, and citation produced by **Copilot** or **Gemini** — treat AI output as a first draft, never final sign-off.
- **ALWAYS** use **Pageless mode** (`File > Page setup > Pageless`) only for digital-first specs/wide tables; switch back to **Pages** (`A4`/`Letter`) before formal PDF archival or printing.
- **ALWAYS** enforce read-only governance explicitly: in Google Docs disable **`Share > Settings > People who can download, copy, and print`** (or use `/copy` URL for template distribution); in Word use **`Encrypt with Password`** or **`Restrict Editing`**.
- **ALWAYS** verify dictation punctuation, Arabic homophones, and technical terminology after **Voice Typing** (`Ctrl+Shift+S` in Docs / `Dictate` in Word).
- **ALWAYS** restore snapshots via **Version History** before destructive bulk rewrites or AI restyling.
- **Limits:** Mind `60` monthly Copilot image credits (plan-dependent) and `10` active Gemini scheduled tasks.

## Reference
- [ai-copilot-gemini-and-governance.md](./references/ai-copilot-gemini-and-governance.md) — Prompt workflows, Smart Chips, protection recipes, Dark Mode & video IDs.
