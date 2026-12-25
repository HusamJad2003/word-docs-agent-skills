---
name: word-mail-merge-forms-and-fields
description: Excel-to-Word Mail Merge, INCLUDEPICTURE/IF fields, fillable Content Controls, table formulas, and numbering.
---

# word-mail-merge-forms-and-fields *(v2.0.0 — Production)*

End-to-end **Word Mail Merge**, dynamic fields (`INCLUDEPICTURE`, `IF`, `\#`/`\@` switches), **Developer fillable forms**, **table formulas (`=SUM(ABOVE)`)**, and **section-based page numbering**.

## When to Use
- Batch letters, certificates, student report cards, ID badges with dynamic photos, fillable intake/admission forms, or Roman→Arabic pagination.

## Hard Engineering & Multilingual Guards
- **ALWAYS** clean Excel row 1 (unique headers, zero blank rows/merged cells), format IDs as Text (`@`), and **close `.xlsx` before merging** (prevents SQL lock errors).
- **ALWAYS** reveal field codes with **`Alt+F9`** and add `\#` / `\@` switches for currency, percentages, zero-padded IDs, and dates; insert braces via **`Ctrl+F9`** (never type `{}`!).
- **ALWAYS** escape Windows image paths with doubled backslashes (`\\`) inside `{ INCLUDEPICTURE "{ MERGEFIELD Photo }" }`, then **`Ctrl+A` → `F9`** to refresh.
- **ALWAYS** build fillable forms with `Developer > Content Controls` and lock layout via `Review > Protect > Restrict Editing > Filling in forms`.
- **ALWAYS** check direction inside `Table Tools > Layout > Formula` (`=SUM(ABOVE)` vs `=SUM(LEFT)`) — text cells trigger `!Syntax Error`.
- **ALWAYS** skip cover/TOC numbering via `Layout > Breaks > Next Page` + unlink **`Link to Previous`** + `Format Page Numbers > Start at: 1` + `Different First Page`.
- **Arabic RTL:** Keep logical UTF-8 Arabic with `<w:bidi/>`; enable Hindi digits only if required (`File > Options > Advanced > Numeral > Hindi`).
- **Verify:** Merge 3 test rows first (`Edit Individual Documents`), refresh fields (`F9`), and inspect exported PDF.

## Reference
- [mail-merge-forms-and-fields.md](./references/mail-merge-forms-and-fields.md) — Field recipes, Content Controls, formulas, certificates & video IDs.
