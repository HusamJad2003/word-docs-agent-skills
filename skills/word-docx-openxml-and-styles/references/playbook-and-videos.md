# Word `.docx`, OOXML, Styles, Mail Merge & Arabic RTL Playbook (`v1.1.0` Experimental)

Deep implementation guide for **Microsoft Word** (ECMA-376 / ISO 29500 OOXML), **`python-docx` + `lxml`**, Mail Merge field switches, and Arabic RTL/BiDi safety. Companion starter: [`templates/word_rtl_report.py`](../../../templates/word_rtl_report.py).

---

## 1. Semantic Styles & Pagination Architecture

Never fake structure with font size + bold. Build every corporate `.docx` on named styles:
- **Title / Subtitle:** Cover page only (suppress from TOC outline level).
- **Heading 1 / 2 / 3:** Assign `outlineLvl` (`0/1/2`), `keep_with_next = True` (bans orphaned headings at page bottom!), consistent `space_before` / `space_after`.
- **Body (`Normal`):** `10–10.5 pt` sans-serif (`Segoe UI`, `Aptos`, `Arial`), `1.20–1.30` line spacing, left-aligned (LTR) or right-aligned (RTL) — avoid narrow justified columns with English URLs (creates rivers of whitespace!).
- **Callout / Quote / Code:** Dedicated paragraph style with left (LTR) or right (RTL) `3 pt` accent border + `#F8FAFC` shading (`w:shd`).
- **Table Rules:** Set `<w:tblHeader/>` on row 0 (auto-repeats across page breaks!), `<w:cantSplit/>` on body rows (stops mid-row splitting!), horizontal `0.5 pt` `#CBD5E1` dividers only (zero heavy black cages).

---

## 2. Section Breaks for Mixed Orientation & Headers

1. Click where Landscape appendix begins → **`Layout > Breaks > Next Page`** (NEVER `Page Break` — Page Breaks share margins/orientation!).
2. On the new section, click **`Layout > Orientation > Landscape`**.
3. Double-click the new section's Header **and** Footer → **turn OFF `Link to Previous`** before editing header widths or margins.
4. Insert another **`Section Break (Next Page)`** to return cleanly to `Portrait`.
5. Remember: in `python-docx`, swapping orientation requires **both** setting `section.orientation = WD_ORIENT.LANDSCAPE` **and** swapping `page_width` ↔ `page_height`!

---

## 3. Native Arabic RTL & BiDi OOXML Rules

Do **not** use `python-bidi` / `arabic-reshaper` / `text[::-1]` inside `.docx` — Word and LibreOffice shape Arabic natively!

| XML Element | Parent | Exact Attribute | Effect |
| :--- | :--- | :--- | :--- |
| `<w:bidi w:val="1"/>` | `<w:sectPr>` | Section-level | Flips column & margin mirroring for RTL binding |
| `<w:bidi w:val="1"/>` | `<w:pPr>` | Paragraph-level | Right-to-left base paragraph direction & punctuation order |
| `<w:rtl w:val="1"/>` | `<w:rPr>` | Run-level (Arabic runs ONLY) | Shapes Arabic run correctly inside mixed BiDi lines |
| `<w:bidiVisual/>` | `<w:tblPr>` | Table-level | Column `0` renders on the **RIGHT** edge |
| `<w:rFonts .../>` | `<w:rPr>` | `w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia` | Populate **all 4 slots** so complex scripts never fall back |
| `<w:bCs/>` / `<w:szCs/>` | `<w:rPr>` | Complex-script bold/size | Ensures bold & size apply equally to Arabic runs |
| `<w:lang .../>` | `<w:rPr>` | `w:val="en-US" w:bidi="ar-SA"` | Enables correct Arabic spellcheck & shaping |

**Mixed BiDi Contract Tip:** Keep English codes, IBANs, phone numbers, URLs, and equations in separate runs **without** `<w:rtl w:val="1"/>`, or wrap inline LTR tokens with Unicode isolates `U+2066` (LRI) … `U+2069` (PDI). Default to Western numerals `0-9` for finance/contracts unless government templates require Hindi-Arabic digits (`٠-٩`).

---

## 4. Mail Merge Formatting Switches (Fix Excel Import Bugs!)

Excel stores dates/currencies as raw numbers, so Word Mail Merge often prints `45832` or `1250.5`. Press **`Alt + F9`** in Word to reveal merge field codes and append switches (`\#`, `\@`):

| Data Type | Raw Merge Field Bug | Fixed Word Field Code | Output |
| :--- | :--- | :--- | :--- |
| Currency (`$`) | `1250.5` | `{ MERGEFIELD Amount \# "$#,##0.00" }` | `$1,250.50` |
| Percentage | `0.1542` | `{ MERGEFIELD Rate \# "0.0%" }` (multiply source ×100) | `15.4%` |
| ISO / EU Date | `7/4/2026` | `{ MERGEFIELD InvoiceDate \@ "dd MMM yyyy" }` | `04 Jul 2026` |
| Zero-Padded ID | `42` | `{ MERGEFIELD EmpID \# "00000" }` | `00042` |
| Postal / National ID | `1.23E+13` | Format Excel column as **Text (`@`)** BEFORE merge! | `12345678901234` |
| Conditional Greeting | blank title | `{ IF { MERGEFIELD Title } <> "" "{ MERGEFIELD Title } " "" }` | `Dr. ` or empty |

**Pre-Merge Hygiene:** Row 1 headers only, zero blank rows, zero merged cells, close exclusive file locks on `.xlsx`, and send a **3-record test preview** before merging 500 letters.

---

## 5. Word `.docx` Troubleshooting Table

| Symptom | Root Cause | Exact Fix |
| :--- | :--- | :--- |
| TOC shows `Error! Bookmark not defined` or wrong pages | Stale cached field values | `Ctrl+A` → `F9` → `Update entire table` (or Word COM `Fields.Update`) |
| Arabic letters separated or wrong punctuation side | Missing `<w:bidi/>` / `<w:rtl/>` or hardcoded `text[::-1]` | Store logical UTF-8 Arabic + apply `<w:bidi/>` & `w:cs` font |
| Table splits awkwardly leaving 1 orphan header | Missing `tblHeader` / `cantSplit` | Add `<w:tblHeader/>` on row 0 and `<w:cantSplit/>` on data rows |
| Landscape page shifts Portrait headers off-margin | `Link to Previous` left ON | Turn OFF `Link to Previous` inside Header/Footer Design tab |
| `python-docx` bold Arabic fails on Word/LibreOffice | Only `run.font.name` set (omits `w:cs` & `w:bCs`) | Populate `w:cs` + `<w:bCs/>` + `<w:szCs/>` in XML |
| File ballooned to 80 MB | Uncompressed screenshots / embedded fonts | `Picture Format > Compress Pictures (150 ppi)` |

---

## 6. Top Verified YouTube Videos (Word & Mail Merge)
- [Mail Merge from Excel to Microsoft Word](https://www.youtube.com/watch?v=mFqCvTOpOL0) — *Technology for Teachers and Students* (`3,755,133`v, EN)
- [Advanced Microsoft Word - Formatting Your Document](https://www.youtube.com/watch?v=Fvrtt0h84Mg) — *Technology for Teachers and Students* (`2,749,053`v, EN)
- [How to Mail Merge in Word, Excel & Outlook](https://www.youtube.com/watch?v=_Efb_oMgxEs) — *Kevin Stratvert* (`2,441,817`v, EN)
- [Mail Merge in MS Word Step by Step](https://www.youtube.com/watch?v=Zc_IhHnde7o) — *Knowledge Circle* (`1,410,564`v, EN)
- [دليلك لتعلم برنامج الكتابة مايكروسوفت وورد من البداية](https://www.youtube.com/watch?v=51l9s_YKN1E) — *Nology - نولوجي* (`8,189,498`v, AR)
- [تعلم برنامج الوورد Microsoft Word 2016](https://www.youtube.com/watch?v=uGCtv6JrqxM) — *Boodolf* (`1,942,978`v, AR)
