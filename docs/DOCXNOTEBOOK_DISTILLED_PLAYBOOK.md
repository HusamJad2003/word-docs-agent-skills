# DocxNotebook Distilled Playbook — Microsoft Word & Google Docs (`v2.0.0` Production)

Canonical English technical reference distilled from all **3 DocxNotebook Studio playbook parts** (`Word_Docs_Part_01`–`03`), preserving exact UI paths, formulas, limits, Arabic RTL engineering rules, and verified source video IDs `[xxxxxxxxxxx]`.

---

## 1. Source Provenance & Exact Counts

| Source Artifact | Scope | Exact Verified Count |
| :--- | :--- | :--- |
| `Word_Docs_Part_01_of_03_265urls` | Mail Merge, Dashboards, Copilot/Gemini, Forms, Protection, RTL | `263` sources (265 URLs) |
| `Word_Docs_Part_02_of_03_265urls` | Section Numbering, `/copy` URL, Table Formulas, Normal RTL, Watermarks | `263` sources (265 URLs) |
| `Word_Docs_Part_03_of_03_157urls` | TOC, Index, Legal Authorities, Booklets, MLA, Track Changes, Macros | `152` sources (157 URLs) |
| **Total Playbook Parts** | **Combined corpus in 3 parts** | **`678` sources** (`687` URLs) |
| **DocxNotebook DB** | Word & Docs ingestion readiness *(brief metadata)* | **`817 / 825` ready (`99.0%`)** |
| **YouTube Catalog CSV** | `data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv` | **`138` videos (`65` EN / `73` AR)** |

---

## 2. Routing to the 6 Specialist Skills

| Domain | Skill |
| :--- | :--- |
| Architecture, 6-Dim Discovery Gate & Parity | [`word-docs-orchestrator`](../skills/word-docs-orchestrator/SKILL.md) |
| Styles, Section Breaks, Arabic RTL XML, Booklets, MLA, `python-docx` | [`word-docx-openxml-and-styles`](../skills/word-docx-openxml-and-styles/SKILL.md) |
| Mail Merge, `INCLUDEPICTURE`, `IF`, Content Controls, Table `=SUM`, Numbering | [`word-mail-merge-forms-and-fields`](../skills/word-mail-merge-forms-and-fields/SKILL.md) |
| Google Docs `DocumentApp`, Docs API `batchUpdate`, `/copy`, Sheets/Forms | [`google-docs-api-and-apps-script`](../skills/google-docs-api-and-apps-script/SKILL.md) |
| Copilot, Gemini, Pageless, Smart Chips, Voice Typing, Anti-Copy Governance | [`word-docs-ai-copilot-and-gemini-workflows`](../skills/word-docs-ai-copilot-and-gemini-workflows/SKILL.md) |
| Unpack/Pack, XSD Validation, Redlining, Arabic RTL QA (`scripts/docx_toolkit/`) | [`word-ooxml-redlining-and-qa-toolkit`](../skills/word-ooxml-redlining-and-qa-toolkit/SKILL.md) |

---

## 3. Core Recipes Distilled from Parts 01–03

### 3.1 Mail Merge, Dynamic Photos & Fields
- **Standard Pipeline `[rGG-In7PAEk]`, `[HOX-Q2sP2B8]`, `[XcimPqNEZ3o]`:** Clean Excel row 1 (no blank rows/merged cells), format IDs as Text (`@`), **close Excel**, then in Word: `Mailings > Start Mail Merge` → `Select Recipients > Use an Existing List` → `Insert Merge Field` → `Finish & Merge > Edit Individual Documents` / `Send Email Messages`. Click **`Yes`** on SQL refresh prompts when reopening.
- **Dynamic Images `[uDgLVyn5_nI]`, `[ddVHWEf-JrQ]`, `[soA9iPPMrUc]`:** Replace single `\` with `\\` in Excel paths (`Ctrl+H`). Insert via `Ctrl+F9`: `{ INCLUDEPICTURE "{ MERGEFIELD Photo }" }`, then `Ctrl+A` → `F9`. Recommended ID card photo size: **`700 × 700 px`**.
- **Pre-Merge Excel Formulas:**
  - Grade `[uDgLVyn5_nI]`: `=IF(N2>=90,"A+",IF(N2>=80,"A",IF(N2>=70,"B",IF(N2>=60,"C",IF(N2>=50,"D","FAIL")))))`
  - Percentage `[XcimPqNEZ3o]`: `=K2*100/J2`

### 3.2 Pagination, Section Breaks & Booklets
- **Single Landscape Page `[4IGRP2wPROw]`:** Turn on `Show/Hide (¶)` → place `Layout > Breaks > Next Page` before and after target page → switch `Orientation > Landscape` → unlink `Link to Previous` in Header/Footer.
- **Skip Cover & Roman→Arabic Numbering `[f4iOj96PoRg]`, `[HxGZmd_0DZI]`, `[5r0c7Lx2CaQ]`:** Insert `Section Break (Next Page)` after cover and after TOC → unlink `Link to Previous` → Section 2: `Format Page Numbers > i, ii, iii (Start at: 1)` → Section 3: `1, 2, 3 (Start at: 1)` → enable `Different First Page` on Section 1.
- **Booklet Printing `[6iNX-nQi5xs]`:** Page Setup → `Margins > Pages > Book fold` (FR: `Disposition livre`, auto-switches to Landscape). Ensure page count is a multiple of `4`; print duplex, flip on **short edge**.

### 3.3 Word Table Formulas & Sample Text
- **Table Formulas `[F-PDc-FmSyk]`, `[1CuvWdFgMfI]`, `[hn77WOHBPLI]`:** `Table Tools > Layout > Formula` supports `=SUM(ABOVE)`, `=SUM(LEFT)`, `AVERAGE`, `COUNT`, `MAX`, `MIN`, `PRODUCT`, `INT`, `ROUND(ABOVE, 2)`. Press `F9` after editing numbers; text inside range raises `!Syntax Error`.
- **Sample Text `[xFKGAyou5jo]`, `[9IVQbAbeDhk]`, `[EYu3yyzdvck]`:** `=rand(5,5)`, `=rand(99)`, `=lorem(p,s)` on a fresh empty line.

### 3.4 Academic Formatting, Arabic `Normal` Style & References
- **Automatic TOC `[9IVQbAbeDhk]`:** Use `Heading 1–3` → `References > Table of Contents > Automatic Table 1` → `Update entire table`.
- **Other References:** Footnotes/Endnotes `[T9_Wh_RhTek]`, Captions `[0Rf0WwsojHw]`, Index (`Mark Entry`) `[s9nuzgm-dSM]`, Table of Authorities `[0YH6sg_yCTk]`.
- **MLA Academic Format `[bnhksX29HL0]`, `[-QFn71wKI0s]`:** `Times New Roman`, `12 pt`, `1 in` margins, Double (`2.0`) spacing, `0.5 in` indent, right-aligned surname + `Plain Number 3` header.
- **Arabic RTL `Normal` Style `[oItEXGseHnQ]`, `[tenNJ9cyOgw]`, `[Sj-oNvZvKHg]`:** Right-to-Left direction + `Right`/`Justify`, `Simplified Arabic`/`Arial` (`14 pt` reports, `15–16 pt` books; `Cairo`/`Dubai`/`Amiri`/`Jameel Noori Nastaleeq` `[ucAEv0o9fAk]`), `H1: 24 pt` `[QWOQrhYfekw]`, `H2: 20 pt` `[KRJ2XyYCnxg]`, `1.5 in` book gutter `[EAYYmG42bGQ]`, `0.2 in` quote indent `[DKL-e_pXDGM]`.
- **OOXML Rule:** Always emit logical Unicode Arabic + `<w:bidi w:val="1"/>` + `<w:rtl w:val="1"/>` + `<w:bidiVisual/>` + all 4 `w:rFonts` slots + `<w:bCs/>`. Never reverse strings or emit Presentation Forms (`U+FB50–U+FDFF`, `U+FE70–U+FEFF`).
- **Text-Only Borders `[gqf3LQqrtZw]`:** `Borders and Shading > Apply to: Text` (not `Paragraph`).
- **Watermarks `[uDUbGdVc7gs]`, `[HQkjQtPq_4w]`:** Always enable `Semitransparent` (text) or `Washout` (image).

### 3.5 Google Docs, Apps Script, AI & Governance
- **Apps Script Dynamic Bounds `[NI7kKWzwcHc]`:** Use `sheet.getLastRow()` (never fixed ranges); stop before **`240s`** (under 6-min limit `[IDG2IRjtRLg]`); call `doc.saveAndClose()` before `getAs(MimeType.PDF)`.
- **Forced Copy Link `[aZH9ULA_l8Y]`:** Viewer access + replace `/edit...` with **`/copy`**.
- **Anti-Copy / Download / Print `[bUMwGPQEdlI]`:** `Share > Settings (gear) > disable download, copy, and print`.
- **Word Protection `[AjncOaA370M]`, `[j3AlztjkTBQ]`:** `File > Info > Protect Document > Encrypt with Password`; `Review > Protect > Restrict Editing > Filling in forms / Read only`.
- **Smart Chips & Links:** `Link to spreadsheet` `[_XHItk9wxb8]`, `Publish to the web` iframe `[suUTqq5vGxk]`, `Insert > eSignature` `[dBI-5-ReqOk]`, Google Docs metric ruler (`cm`) via UK web language `[rvhWpozmbiI]` (recommended margins: `2 cm` left, `1.5 cm` right/top/bottom `[rtpPgo3CaSM]`).
- **AI & Voice:** Word `Copilot` + `Generate an image` (`60` monthly credits `[GsX_rcHG_yo]`); Google Docs `Gemini` (`Alt+I` `[VIcdR9Enf8c]`, max `10` active tasks `[ntVTAaHL5KM]`); Word `Dictate` vs Docs `Tools > Voice typing` (`Ctrl+Shift+S`) `[jD1Qntocbrs]`, `[qyM7mKiNkhk]`.
- **Diagnostics & UX:** `winword /safe` `[hTyJFEFccU4]`, `Ctrl+F1` ribbon toggle `[5hmgmeph_PY]`, `Show/Hide ¶` blank-page fix `[uSpujJS95X4]`, `Dark Mode > Switch Modes` `[EUp7clOLqQE]`, Clipboard history (`24` items) `[-guGZ9nAzCY]`.

---

## 4. Verified Operational Limits Summary

- **Word:** `32 MB` text / `512 MB` total `.docx` · `63` table cols max `[TgxrGcawtEE]` · `24` clipboard items `[-guGZ9nAzCY]` · `10–500%` zoom `[AURyaIw8ZuM]` · `50` recent docs `[5hmgmeph_PY]` · `9` outline levels `[94RvmHLWj18]` · `60` monthly Copilot image credits `[GsX_rcHG_yo]`.
- **Google Docs / Workspace:** `1.02M` chars text · `50 MB` `.docx` import · `6 min` Apps Script runtime `[IDG2IRjtRLg]` · `15 GB` free Drive `[urlG0Hr4frk]` · `30-day` trash `[G5B6ksOKlYI]` · `10` active Gemini scheduled tasks `[ntVTAaHL5KM]`.

---

## 5. Ready-to-Build Project Blueprints
1. **Automated Mail Merge Production Hub** — Excel `.xlsx` source + Word template (`INCLUDEPICTURE` + `IF` switches) + Outlook dispatch (`[rGG-In7PAEk]`, `[uDgLVyn5_nI]`).
2. **Corporate Multi-Section Report Template** — Cover + Roman TOC + Arabic body + Landscape appendix + `Semitransparent` watermark (`[HxGZmd_0DZI]`, `[4IGRP2wPROw]`).
3. **Academic Thesis / MLA Publication System** — Named Styles, TOC, Footnotes, Hanging Indent, `docx_toolkit` QA (`[bnhksX29HL0]`, `[9IVQbAbeDhk]`).
4. **Fillable Intake Forms & Secured Agreements** — `Developer > Content Controls` + `Restrict Editing` (`[mRTQxVauzr0]`, `[j3AlztjkTBQ]`).
5. **Custom Certificates Generator** — Landscape + `Page Borders (Art)` + `WordArt (Arch Up)` + Mail Merge (`[fx_dX2fR6yM]`, `[rBP9vnkp5rM]`).
6. **Cloud Sheet-to-Doc PDF Pipeline** — `google_docs_template.gs` + `ScriptProperties` + `LockService` + `saveAndClose()` + forced `/copy` distribution.
