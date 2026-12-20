# Google Docs API, Apps Script `DocumentApp` & PDF Automation (`v1.1.0` Experimental)

Production guide for **Google Docs** template automation, **Docs API v1 `batchUpdate`**, **Apps Script** batch safety, **Gemini Workspace** drafting, and **RTL/Word round-trip hygiene**. Companion starter: [`templates/google_docs_template.gs`](../../../templates/google_docs_template.gs).

---

## 1. Choosing the Right Automation Layer

| Layer | Best For | Key Strength | Major Limitation |
| :--- | :--- | :--- | :--- |
| **`DocumentApp` (Apps Script)** | Sheet-to-Doc invoices, certificates, HR letters | Built-in OAuth, zero infra, simple `replaceText()` | Slow on >500 edits; 6-min execution cap |
| **Google Docs REST API v1 (`batchUpdate`)** | External Python/Node backends, structured tables & headings | Atomic bulk edits, precise UTF-16 index math | Steep learning curve (index shifts after edits!) |
| **Google Workspace Gemini** | First-draft memos, tone rewrite, action summaries | Fast native side panel inside Docs | Always human-verify numbers, legal clauses & citations |

---

## 2. Docs API `batchUpdate` Golden Rule (Reverse-Index Order!)

When inserting/deleting multiple spans inside a Google Doc via REST API (`documents.batchUpdate`), **always sort mutations from HIGHEST `startIndex` down to LOWEST `startIndex`** — or use `replaceAllText` which manages index shifting automatically:

```json
{
  "requests": [
    {
      "replaceAllText": {
        "containsText": { "text": "{{CLIENT_NAME}}", "matchCase": true },
        "replaceText": "Al Noor Trading LLC"
      }
    },
    {
      "replaceAllText": {
        "containsText": { "text": "{{ISSUE_DATE}}", "matchCase": true },
        "replaceText": "2026-12-20"
      }
    }
  ]
}
```
- **UTF-16 Caution:** Docs API indices count **UTF-16 code units**, not visual characters — emoji (`😀`) count as `2` units! Never compute indices with naive slicing when emoji or supplementary Unicode exist.

---

## 3. Safe Sheet-to-Doc-to-PDF Batch Architecture

1. **Master Template Protection:** Set master Google Doc permissions to **Viewer** for operators; script calls `makeCopy()` into an output folder.
2. **Configuration via `ScriptProperties`:** Store `TEMPLATE_DOC_ID` and `OUTPUT_FOLDER_ID` in `Project Settings > Script Properties` — zero hardcoded IDs or tokens in code!
3. **Regex Escaping:** `body.replaceText(searchPattern, replacement)` treats the first argument as **regex** (unlike `replaceAllText`!). Always escape `{`, `}`, `.`, `(`, `)`, `+`, `$`, `?`, `^`, `[`, `]`, `\`.
4. **Flush Before PDF Export:** ALWAYS call **`doc.saveAndClose()`** before `copyFile.getAs(MimeType.PDF)` — otherwise the PDF renders stale un-replaced `{{TOKENS}}`!
5. **Idempotency & Concurrency:** Wrap batch runs in `LockService.getScriptLock()` and skip rows that already contain a generated `PDF_URL` (prevents duplicate invoices on retries!).
6. **Chunked Trigger Pattern:** Stop gracefully at `elapsed > 240s` (under the 6-min execution limit) and let a time-driven trigger finish remaining rows.

---

## 4. Word `.docx` ↔ Google Docs Round-Trip Traps

| Element | Word → Google Docs | Google Docs → Word (`.docx`) | Fix |
| :--- | :--- | :--- | :--- |
| Custom Fonts | Uninstalled fonts substitute silently | Google Fonts (`Cairo`/`Tajawal`) may drop on offline Windows | Stick to `Arial`/`Calibri`/`Roboto` or embed fonts in Word |
| Floating Textboxes & Shapes | Shift anchor or flatten inside Drawing | Occasionally clip text inside `w:txbxContent` | Use borderless tables instead of floating boxes |
| Arabic RTL Tables | Table column order can flip visually | Check `<w:bidiVisual/>` & paragraph direction | Re-verify column 0 side in exported PDF |
| Complex Nested Styles | Flattened or renamed `Heading 1` variants | Clean for standard `H1–H3` | Audit Navigation Pane after conversion |
| Smart Chips (`@date`, `@file`) | N/A | Export as static plain text | Document static loss if archiving to `.docx` |

---

## 5. Official Limits & Troubleshooting Table

| Error / Symptom | Cause | Exact Fix |
| :--- | :--- | :--- |
| `Exceeded maximum execution time` | >360s loop generating PDFs | Batch 25 rows/run + `PDF_URL` resume check |
| `Service invoked too many times` | Rapid `DriveApp`/`DocumentApp` calls | Add `Utilities.sleep(300)` + exponential backoff |
| PDF still shows `{{CLIENT_NAME}}` | Forgot `doc.saveAndClose()` before `getAs(PDF)` | Always call `saveAndClose()` then convert file |
| `Invalid regular expression` in `replaceText` | Unescaped `{{` or `$` in pattern | Pass through `escapeRegExp_()` helper first |
| Arabic text looks left-aligned in exported PDF | `p.setRightToLeft(true)` omitted | Set `HorizontalAlignment.RIGHT` + `setRightToLeft(true)` |
| `Permission denied` on `makeCopy()` | Trigger user lacks View on template or Create on folder | Share explicitly or run as service owner |

---

## 6. Top Verified YouTube Videos (Google Docs, AI & Apps Script)
- [How To Use Google Gemini To Create a Google Sheets Dashboard](https://www.youtube.com/watch?v=zkGoagGpeuY) — *AIC Certified Accountants* (`436,273`v, EN)
- [How to Mail Merge in Word, Excel & Outlook](https://www.youtube.com/watch?v=_Efb_oMgxEs) — *Kevin Stratvert* (`2,441,817`v, EN)
- [Word Full Course Tutorial](https://www.youtube.com/watch?v=oTX-rINkrJc) — *Learn Skills Daily* (`497,162`v, EN)
- [شرح برنامج وورد كاامل بكل سهولة](https://www.youtube.com/watch?v=dxq8lPcmwyk) — *جيل تكس - Geel Techs* (`1,097,107`v, AR)

**Note:** For Gmail/email delivery of exported PDFs, pair cleanly with `outlook-gmail-agent-skills` (respecting daily quota limits!).
