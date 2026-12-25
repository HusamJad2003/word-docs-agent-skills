# Google Docs API, Apps Script `DocumentApp` & PDF Automation (`v2.0.0` Production)

Production guide for **Google Docs** template automation, **Docs API v1 `batchUpdate`**, **Apps Script** batch safety, **Sheets/Forms linking**, and **Word round-trip hygiene**. Companion starter: [`templates/google_docs_template.gs`](../../../templates/google_docs_template.gs). Gemini AI, Pageless mode, Smart Chips, Voice Typing & Governance live in `word-docs-ai-copilot-and-gemini-workflows`.

---

## 1. Choosing the Right Automation Layer

| Layer | Best For | Key Strength | Major Limitation |
| :--- | :--- | :--- | :--- |
| **`DocumentApp` (Apps Script)** | Sheet-to-Doc invoices, certificates, HR letters | Built-in OAuth, zero infra, simple `replaceText()` | Slow on >500 edits; **6-min cap** `[IDG2IRjtRLg]` |
| **Google Docs REST API v1 (`batchUpdate`)** | External Python/Node backends, structured tables/headings | Atomic bulk edits, exact UTF-16 index math | Index shift hazard on sequential edits |
| **Google Workspace Gemini** | First drafts, tone rewrite, visual brainstorming | Native side panel (`Alt+I`) | Human-verify every number, clause & citation |

---

## 2. Docs API `batchUpdate` Golden Rule (Reverse-Index Order!)

When inserting/deleting spans via `documents.batchUpdate`, **sort mutations from HIGHEST `startIndex` down to LOWEST** — or prefer `replaceAllText`, which handles shifting automatically:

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
        "replaceText": "2026-12-25"
      }
    }
  ]
}
```
- **UTF-16 Caution:** Docs API indices count **UTF-16 code units**, not Python codepoints — emoji (`😀`) count as `2` units!

---

## 3. Safe Sheet-to-Doc-to-PDF Batch Architecture

1. **Master Template Protection:** Operators get **Viewer**; script calls `makeCopy()` into an output folder.
2. **`ScriptProperties` Only:** Store `TEMPLATE_DOC_ID` & `OUTPUT_FOLDER_ID` in `Project Settings > Script Properties` (zero hardcoded IDs/secrets).
3. **Regex Escaping:** `body.replaceText(pattern, replacement)` evaluates **regex**! Always escape `{ } . ( ) + $ ? ^ [ ] \`.
4. **Flush Before PDF Export:** ALWAYS call **`doc.saveAndClose()`** before `copyFile.getAs(MimeType.PDF)` — otherwise `{{TOKENS}}` leak into the PDF.
5. **Idempotency & Concurrency:** Wrap loops in `LockService.getScriptLock()` and skip rows with existing `PDF_URL`.
6. **Chunked Trigger:** Stop gracefully at `elapsed > 240s` (under 6-min cap `[IDG2IRjtRLg]`) and resume via time-driven trigger.
7. **Dynamic Sheet Bounds `[NI7kKWzwcHc]`:** Always use `sheet.getLastRow()` instead of fixed ranges!

```javascript
// Highlight cells dynamically without hardcoded row limits [NI7kKWzwcHc]
function highlightAboveThreshold(threshold) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var vals = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  var colors = vals.map(function (r) {
    return [Number(r[0]) > threshold ? '#FEF08A' : '#FFFFFF'];
  });
  sheet.getRange(2, 2, lastRow - 1, 1).setBackgrounds(colors);
}
```

---

## 4. Practical Google Docs Recipes (from DocxNotebook)

- **Forced Copy URL `[aZH9ULA_l8Y]`:** Share as `Anyone with the link` → `Viewer`, copy URL, replace `/edit...` at the end with **`/copy`**. Users are prompted to click *Make a copy*.
- **Link to Google Sheets `[_XHItk9wxb8]`:** Copy cells in Sheets → Paste in Docs → select **`Link to spreadsheet`**. Click `Update` whenever source rows change.
- **Google Forms Integration `[NTGh0fZjNkU]`, `[tCVNiIvHqZM]`:** Use Forms (`forms.google.com`) for external quizzes/intake → `Responses > Link to Sheets` with automatic timestamps (`=SPARKLINE(B5:E5)` for inline progress).
- **Publish to the Web / Embed `[suUTqq5vGxk]`:** `File > Share > Publish to the web` → copy `<iframe>` snippet into Google Sites or internal portals.
- **Switch Ruler Units to Metric (`cm`) `[rvhWpozmbiI]`:** Google Account → `Personal info > General preferences for the web > Language` → set to **English (United Kingdom)**. Recommended metric margins `[rtpPgo3CaSM]`: Left `2 cm`, Right/Top/Bottom `1.5 cm`.
- **Native eSignature `[dBI-5-ReqOk]`:** Workspace accounts can insert signature blocks via `Insert > eSignature`.
- **Arabic RTL `[v6gDpcBnCnQ]`:** Click right-to-left paragraph direction icon in toolbar, or `p.setRightToLeft(true)` + `HorizontalAlignment.RIGHT` in Apps Script.
- **Quick Create:** Navigate to `docs.new` / `doc.new` `[84oqNE_MZN0]`.

---

## 5. Word `.docx` ↔ Google Docs Round-Trip Traps

| Element | Word → Google Docs | Google Docs → Word (`.docx`) | Fix |
| :--- | :--- | :--- | :--- |
| Custom Fonts | Substitutes silently | Google Fonts (`Cairo`/`Tajawal`) may drop offline | Prefer `Arial`/`Calibri`/`Roboto` or embed in Word |
| Floating Textboxes & Shapes | Shift anchor or flatten | Occasionally clip inside `w:txbxContent` | Use borderless tables instead |
| Arabic RTL Tables | Column order can flip | Check `<w:bidiVisual/>` | Verify col 0 edge in PDF + run `docx_rtl.py` |
| Nested Styles | Flattened or renamed | Clean for standard `H1–H3` | Audit Navigation Pane post-import |
| Smart Chips (`@date`, `@file`) | N/A | Export as static text | Document loss if archiving to `.docx` |
| `SEQ` / `IF` / `INCLUDEPICTURE` | Flatten on import | N/A | Keep complex Mail Merge in Word `.docx` |

---

## 6. Official Limits & Troubleshooting Table

| Error / Symptom | Cause | Exact Fix |
| :--- | :--- | :--- |
| `Exceeded maximum execution time` | >360s loop `[IDG2IRjtRLg]` | Chunk 20–40 rows/run, stop at `240s`, resume via `PDF_URL` |
| `Service invoked too many times` | Rapid Drive/Docs calls | `Utilities.sleep(300)` + exponential backoff; batch `setBackgrounds` |
| PDF still shows `{{CLIENT_NAME}}` | Omitted `doc.saveAndClose()` | Always call `saveAndClose()` before `getAs(MimeType.PDF)` |
| `Invalid regular expression` | Unescaped `{{` or `$` | Pass search pattern through `escapeRegExp_()` |
| Arabic left-aligned in exported PDF | Missing `setRightToLeft(true)` | Set `RIGHT` alignment + `setRightToLeft(true)` |
| `Permission denied` on `makeCopy()` | Trigger user lacks View/Create | Share explicitly or run as service owner |
| Ruler stuck in inches | US English web locale | Switch Google Account web language to UK `[rvhWpozmbiI]` |

---

## 7. Verified Videos
- [How To Use Google Gemini To Create a Google Sheets Dashboard](https://www.youtube.com/watch?v=zkGoagGpeuY) (`436,273`v, EN)
- [How to Mail Merge in Word, Excel & Outlook](https://www.youtube.com/watch?v=_Efb_oMgxEs) (`2,441,817`v, EN)
- DocxNotebook IDs: `[NI7kKWzwcHc]`, `[IDG2IRjtRLg]`, `[aZH9ULA_l8Y]`, `[_XHItk9wxb8]`, `[suUTqq5vGxk]`, `[rvhWpozmbiI]`, `[rtpPgo3CaSM]`, `[dBI-5-ReqOk]`, `[v6gDpcBnCnQ]`.

**Note:** For Gmail/Outlook PDF dispatch, pair with `outlook-gmail-agent-skills` (respecting anti-ban rate caps).
