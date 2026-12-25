# Word Mail Merge, Dynamic Fields, Fillable Forms & Table Formulas (`v2.0.0` Production)

Complete reference for Excel→Word Mail Merge pipelines, `INCLUDEPICTURE`/`IF` fields, formatting switches, Developer Content Controls, Word table formulas, and section-based pagination.

---

## 1. Excel → Word Mail Merge Pipeline `[rGG-In7PAEk]`, `[HOX-Q2sP2B8]`, `[XcimPqNEZ3o]`

1. **Prepare Excel Source (`Students.xlsx` / `Clients.xlsx`):**
   - Row 1 contains clean column headers (`First_Name`, `Email_Address`, `Photo`, `Amount`, `EmpID`).
   - Zero blank rows, zero merged cells, zero summary totals mixed into data rows.
   - Format postal codes, phone numbers, and National IDs as **Text (`@`)** BEFORE entering values (prevents `1.23E+13`).
   - Optional pre-merge formulas in Excel:
     - Letter grade `[uDgLVyn5_nI]`: `=IF(N2>=90,"A+",IF(N2>=80,"A",IF(N2>=70,"B",IF(N2>=60,"C",IF(N2>=50,"D","FAIL")))))`
     - Percentage `[XcimPqNEZ3o]`: `=K2*100/J2` *(guard zero denominator with `IFERROR`)*
   - **Save and CLOSE Excel completely** before connecting from Word!
2. **Start Mail Merge:** `Mailings > Start Mail Merge > Letters` (or `E-mail Messages` `[rGG-In7PAEk]` / `Labels` / `Envelopes`).
3. **Connect Recipients:** `Mailings > Select Recipients > Use an Existing List...` → choose `.xlsx` → select worksheet → `OK` `[MTKo0bDlXIY]`.
   - *Reopen Prompt:* Always click **`Yes`** when Word asks to run the SQL command to refresh linked data `[XcimPqNEZ3o]`.
4. **Insert Fields:** `Mailings > Insert Merge Field` → place fields naturally in the layout `[rGG-In7PAEk]`.
5. **Preview 3 Records:** Click `Preview Results`, verify formatting, Arabic direction, dates, and zero truncated text.
6. **Execute Output:**
   - Generate merged Word doc: `Finish & Merge > Edit Individual Documents > All > OK` `[nveHLMKxUfc]`, `[BMWTpwi2U0o]`.
   - Email dispatch: `Finish & Merge > Send Email Messages` (pair with `outlook-gmail-agent-skills` to respect Exchange/Outlook throttling and anti-ban daily caps!).

---

## 2. Field Codes, Formatting Switches & Dynamic Images (`Alt+F9` / `Ctrl+F9`)

Always insert curly field braces `{ }` using **`Ctrl+F9`** — typing literal braces does NOT create a Word field! Press **`Alt+F9`** to toggle field code view, and **`Ctrl+A` → `F9`** to recalculate all fields.

| Use Case | Raw Bug | Fixed Word Field Code | Result |
| :--- | :--- | :--- | :--- |
| Currency (`$`) | `1250.5` | `{ MERGEFIELD Amount \# "$#,##0.00" }` | `$1,250.50` |
| Percentage | `0.1542` | `{ MERGEFIELD Rate \# "0.0%" }` *(×100 in Excel if decimal)* | `15.4%` |
| Formatted Date | `7/4/2026` | `{ MERGEFIELD InvoiceDate \@ "dd MMM yyyy" }` | `04 Jul 2026` |
| Zero-Padded ID | `42` | `{ MERGEFIELD EmpID \# "00000" }` | `00042` |
| Conditional Greeting | blank title | `{ IF { MERGEFIELD Title } <> "" "{ MERGEFIELD Title } " "" }` | `Dr. ` or empty |
| Dynamic Photo / ID Badge | broken path | `{ INCLUDEPICTURE "{ MERGEFIELD Photo }" }` `[uDgLVyn5_nI]` | Embedded photo |

### Dynamic Photo Checklist (`INCLUDEPICTURE`) `[ddVHWEf-JrQ]`, `[soA9iPPMrUc]`
1. **Escape backslashes in Excel:** Press `Ctrl+H` → Find `\` → Replace with **`\\`** (single `\` acts as an escape character in Word field paths!).
2. **Recommended ID Card Photo Size:** **`700 × 700 px`** `[ddVHWEf-JrQ]` (consistent square aspect ratio prevents clipping).
3. After `Edit Individual Documents`, press **`Ctrl+A` → `F9`** to force Word to load every unique image.
4. For portable distribution, break links before emailing (`Ctrl+A` → `Ctrl+Shift+F9`, or embed via `Insert` macro) so recipients without your local drive still see the photos!

---

## 3. Fillable Forms (`Developer > Content Controls`) `[lPmMaNM5rjk]`, `[mRTQxVauzr0]`, `[AVBvsDjh-R8]`

1. **Enable Developer Tab:** `File > Options > Customize Ribbon` → check **`Developer`**.
2. **Lay Out Form Structure:** Use a clean borderless or light-ruled Word table (avoid floating textboxes!).
3. **Insert Content Controls (`Developer > Controls`):**
   - `Plain Text` (names, IDs, single-line codes) / `Rich Text` (multi-line notes)
   - `Drop-Down List` / `Combo Box` (click `Properties` to add options & placeholder text)
   - `Check Box` (yes/no declarations)
   - `Date Picker` (ISO/localized date selection)
   - `Picture Content Control` (applicant photo upload box)
4. **Lock the Form `[j3AlztjkTBQ]`:**
   - `Review > Protect > Restrict Editing`
   - Check `Allow only this type of editing in the document` → choose **`Filling in forms`** (or `No changes (Read only)` for static forms).
   - Click **`Yes, Start Enforcing Protection`** and set a strong password (store securely outside the `.docx`).
5. **Cloud Alternative:** For external anonymous intake with automatic spreadsheet capture, use **Google Forms** (`forms.google.com`) `[NTGh0fZjNkU]` or **Google Docs `Insert > Dropdown`** `[mRTQxVauzr0]`.

---

## 4. Word Table Formulas `[F-PDc-FmSyk]`, `[1CuvWdFgMfI]`, `[hn77WOHBPLI]`

Place cursor inside the target cell → **`Table Tools > Layout > Formula`**:

| Formula | Purpose | Notes |
| :--- | :--- | :--- |
| `=SUM(ABOVE)` | Sum numeric column above | Stops at blank/text cell — check! |
| `=SUM(LEFT)` | Sum numeric row to the left | Always verify direction `[iLM526B3uVY]` |
| `=AVERAGE(ABOVE)` | Mean of numeric cells | Also supports `LEFT`, `RIGHT`, `BELOW` |
| `=COUNT(ABOVE)` | Count numeric cells | Ignores header text |
| `=MAX(ABOVE)` / `=MIN(ABOVE)` | Highest / lowest value | Useful for report cards |
| `=PRODUCT(ABOVE)` | Multiply values | Quantity × Unit Price |
| `=INT(ABOVE)` / `=ROUND(ABOVE, 2)` | Integer / rounded decimal | Pair with `\# "0.00"` number format |

- **Critical Pitfall:** Word table formulas do **NOT** auto-recalculate like Excel! After editing any number, select the cell (or **`Ctrl+A`**) and press **`F9`** `[hn77WOHBPLI]`.
- **`!Syntax Error` / `!Undefined Bookmark`:** Triggered by non-numeric text inside range, typos, or wrong direction keyword `[1CuvWdFgMfI]`, `[F-PDc-FmSyk]`.
- **When Complex Math Is Needed:** Embed or link an Excel object instead: `Insert > Text > Object > Microsoft Excel Worksheet` `[1_0xrMwcHUU]`.

---

## 5. Section Breaks & Skip-Cover / Roman-to-Arabic Page Numbering `[f4iOj96PoRg]`, `[HxGZmd_0DZI]`, `[uSpujJS95X4]`

Goal: **Page 1 = Cover (no number)**, **Page 2–3 = TOC / Preface (`i, ii`)**, **Page 4+ = Body (`1, 2, 3...`)**:

1. Turn ON **`Home > Show/Hide (¶)`**.
2. End of Cover → `Layout > Breaks > Next Page` *(Section 2 starts on Page 2)*.
3. End of TOC/Preface → `Layout > Breaks > Next Page` *(Section 3 starts on Page 4)*.
4. In **Section 2 Footer**: turn OFF **`Link to Previous`** → `Insert > Page Number > Format Page Numbers` → `Number format: i, ii, iii...`, `Start at: 1` → insert bottom page number.
5. In **Section 3 Footer**: turn OFF **`Link to Previous`** → `Format Page Numbers` → `Number format: 1, 2, 3...`, `Start at: 1` → insert bottom page number.
6. In **Section 1**: enable **`Different First Page`** `[5r0c7Lx2CaQ]` and leave Section 1 footer empty.
7. Delete any stray blank page caused by a trailing `¶` after a Section Break `[uSpujJS95X4]`.

---

## 6. Arabic RTL Mail Merge & Custom Certificates `[fx_dX2fR6yM]`, `[rBP9vnkp5rM]`

- **Arabic RTL Merge:** Build the master template with `<w:bidi w:val="1"/>` on every paragraph/section, `<w:bidiVisual/>` on tables, and populated `w:cs` fonts. Validate the template **and** sample merged output via `python scripts/docx_toolkit/validate.py merged.docx --strict-rtl`.
- **Hindi-Arabic Numerals (`٠-٩`) in Word UI `[2Yvxp9N6w6I]`:** `File > Options > Advanced > Show document content > Numeral > Hindi` (choose `Context` for automatic AR/EN switching, or `Arabic` for Western `0-9`).
- **Certificates Blueprint:** `Landscape` orientation + `Design > Page Borders > Art` + `WordArt > Text Effects > Transform > Warp / Arch Up` + merged attendee name + date + QR/ID code.

---

## 7. Verified Video References
- [Mail Merge from Excel to Microsoft Word](https://www.youtube.com/watch?v=mFqCvTOpOL0) (`3,755,133`v, EN)
- [How to Mail Merge in Word, Excel & Outlook](https://www.youtube.com/watch?v=_Efb_oMgxEs) (`2,441,817`v, EN)
- [Mail Merge in MS Word Step by Step](https://www.youtube.com/watch?v=Zc_IhHnde7o) (`1,410,564`v, EN)
- DocxNotebook IDs: `[rGG-In7PAEk]`, `[uDgLVyn5_nI]`, `[ddVHWEf-JrQ]`, `[soA9iPPMrUc]`, `[lPmMaNM5rjk]`, `[mRTQxVauzr0]`, `[F-PDc-FmSyk]`, `[1CuvWdFgMfI]`, `[f4iOj96PoRg]`, `[HxGZmd_0DZI]`, `[2Yvxp9N6w6I]`.
