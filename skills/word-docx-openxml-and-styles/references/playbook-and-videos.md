# Word `.docx`, OOXML, Styles, Academic/Booklet Layouts & Arabic RTL (`v2.0.0` Production)

Deep implementation guide for **Microsoft Word** (ECMA-376 / ISO 29500 OOXML), **`python-docx` + `lxml`**, academic/booklet pagination, and Arabic RTL/BiDi safety. Companion starter: [`templates/word_rtl_report.py`](../../../templates/word_rtl_report.py). Mail Merge, Forms & Table Formulas live in `word-mail-merge-forms-and-fields`.

---

## 1. Semantic Styles & Standard Typographic Scales

Never fake structure with font size + bold. Modify named styles once (`Home > Styles > Right-click > Modify`, tick **`New documents based on this template`** `[8Rbzt8vdRjE]`):

- **Corporate Report (LTR):** `Normal` `10–10.5 pt` (`Segoe UI`, `Aptos`, `Arial`), `1.20–1.30` line spacing; `Heading 1` `16–18 pt` bold; `Heading 2` `12.5–14 pt` bold; `keep_with_next = True`.
- **Arabic Book / Long-Form RTL `[oItEXGseHnQ]`, `[tenNJ9cyOgw]`, `[Sj-oNvZvKHg]`:**
  - Body `Normal`: `14 pt` (`Simplified Arabic`/`Arial`) for reports, or `15–16 pt` for books (`Cairo`, `Dubai`, `Amiri`, `Jameel Noori Nastaleeq` for Urdu `[ucAEv0o9fAk]`).
  - `Heading 1`: `24 pt` `[QWOQrhYfekw]`; `Heading 2`: `20 pt` `[KRJ2XyYCnxg]`.
  - Line spacing: `1.5` or `Double` for theses `[UrTRzo1DNNA]`; `First line indent`: `0.5 in`; quotes/Quranic verses: `0.2 in` Before/After indent `[DKL-e_pXDGM]`.
  - Binding gutter (books): `1.5 in` `[EAYYmG42bGQ]`.
  - Alignment: `Right-to-Left` + `Right` or `Justify` (`Ctrl+J`, avoiding rivers on narrow columns with URLs) `[5ho3i6kykE8]`.
- **MLA Academic Essay `[bnhksX29HL0]`, `[-QFn71wKI0s]`:**
  - `Normal`: `Times New Roman`, `12 pt`, margins `1 in` all sides, line spacing `2.0` (Double), `0.5 in` first-line indent (`Hanging Indent` on *Works Cited*).
  - Header: Right-aligned surname + `Page Number > Top of Page > Plain Number 3`.
- **Borders on Text Only `[gqf3LQqrtZw]`:** `Home > Paragraph > Borders and Shading` → set **Apply to: `Text`** (not `Paragraph`) so pressing `Enter` doesn't drag the box downward.
- **Tables:** `<w:tblHeader/>` on row 0, `<w:cantSplit/>` on body rows, soft horizontal `#CBD5E1` rules, `Table Tools > Layout > AutoFit > AutoFit to Contents` `[1TxdGg8mbMA]` or `AutoFit Window` `[pQK0fg4EXRQ]`. Max `63` columns via dialog `[TgxrGcawtEE]`.
- **Watermarks `[uDUbGdVc7gs]`, `[HQkjQtPq_4w]`:** `Design > Watermark > Custom Watermark` → enable **`Semitransparent`** (text) or **`Washout`** (image). For header backgrounds, set `Wrap Text > Behind Text` and reduce saturation in `Picture Format > Color` `[YaaALb_uJXk]`.
- **Sample Text Generators:** `=rand(5,5)` (`p` paragraphs, `s` sentences) `[xFKGAyou5jo]`, `=rand(99)` `[9IVQbAbeDhk]`, `=lorem(p,s)` `[EYu3yyzdvck]` (must be typed on a fresh empty line!).

---

## 2. Section Breaks, Mixed Orientation & Booklet Printing

### Mixed Portrait ↔ Landscape `[4IGRP2wPROw]`
1. Turn ON **`Home > Paragraph > Show/Hide (¶)`**.
2. Place **`Layout > Breaks > Next Page`** both **before** and **after** the wide-table page (NEVER `Ctrl+Enter` Page Break — Page Breaks share orientation!).
3. Inside the isolated section, set **`Layout > Orientation > Landscape`**.
4. Open Header/Footer in the new section and turn OFF **`Link to Previous`** before changing widths/tab stops.
5. In `python-docx`, ALWAYS set `section.orientation = WD_ORIENT.LANDSCAPE` **AND** swap `page_width` ↔ `page_height`!

### Booklet Printing (`Book Fold` / `Disposition livre`) `[6iNX-nQi5xs]`
1. Open Page Setup dialog → `Margins > Pages > Multiple pages: Book fold` (French UI: `Mise en page > Marges > Pages > Disposition livre`; auto-switches to Landscape).
2. Ensure total page count is a **multiple of `4`** (add intentional blank/notes pages if needed).
3. Print duplex (`Recto verso`), **Flip on short edge** (`bord le plus petit`).

---

## 3. Native Arabic RTL & BiDi OOXML Rules

Do **NOT** use `python-bidi` / `arabic-reshaper` / `text[::-1]` inside `.docx` — Word and LibreOffice shape logical Unicode Arabic natively! Run `scripts/docx_toolkit/validate.py --strict-rtl` to enforce these rules automatically:

| XML Element | Parent | Exact Attribute | Effect |
| :--- | :--- | :--- | :--- |
| `<w:bidi w:val="1"/>` | `<w:sectPr>` | Section-level | Mirrors columns & margins for RTL binding |
| `<w:bidi w:val="1"/>` | `<w:pPr>` | Paragraph-level | Right-to-left base direction & punctuation |
| `<w:rtl w:val="1"/>` | `<w:rPr>` | Run-level (Arabic runs ONLY) | Proper shaping inside mixed BiDi lines |
| `<w:bidiVisual/>` | `<w:tblPr>` | Table-level | Column `0` renders on the **RIGHT** edge |
| `<w:rFonts .../>` | `<w:rPr>` | `w:ascii`, `w:hAnsi`, `w:cs`, `w:eastAsia` | Populate **all 4 slots** |
| `<w:bCs/>` / `<w:szCs/>` | `<w:rPr>` | Complex-script bold/size | Prevents bold/size dropping on Arabic |
| `<w:lang .../>` | `<w:rPr>` | `w:val="en-US" w:bidi="ar-SA"` | Arabic proofing & shaping |

**Mixed BiDi Runs:** Keep Latin codes, IBANs, URLs, phones, and equations in runs **without** `<w:rtl w:val="1"/>`, or isolate inline LTR tokens with `U+2066` (LRI) … `U+2069` (PDI). For Hindi-Arabic digits (`٠-٩`) in Word UI: `File > Options > Advanced > Numeral > Hindi` `[2Yvxp9N6w6I]`.

---

## 4. Word Reference Features & Diagnostics

- **Automatic TOC:** Apply `Heading 1–3`, then `References > Table of Contents > Automatic Table 1`. Update via `Ctrl+A` → `F9` → `Update entire table` `[9IVQbAbeDhk]`.
- **Academic & Legal References:** `References > Footnotes / Endnotes` `[T9_Wh_RhTek]`, `Captions` `[0Rf0WwsojHw]`, `Index > Mark Entry` `[s9nuzgm-dSM]`, `Table of Authorities` `[0YH6sg_yCTk]`.
- **Dark Mode Without Changing Print Output:** `File > Account > Office Theme > Black`, toggle canvas via `View > Dark Mode > Switch Modes` `[EUp7clOLqQE]`.
- **Clipboard & Safe Mode:** Multi-item Clipboard holds **`24` items** `[-guGZ9nAzCY]`. Run **`winword /safe`** (`Win+R`) to launch without corrupt add-ins `[hTyJFEFccU4]`.
- **Bookmarks & Internal Hyperlinks:** `Insert > Links > Hyperlink` (`Ctrl+K`) `[22u3wjia8b4]`.
- **Macros:** `View > Macros > Record Macro` `[SufK3GDXRgU]`.

---

## 5. Word `.docx` Troubleshooting Table

| Symptom | Root Cause | Exact Fix |
| :--- | :--- | :--- |
| TOC shows `Error! Bookmark not defined` / wrong pages | Stale cached fields | `Ctrl+A` → `F9` → `Update entire table` `[gxTNbc5WkSQ]` |
| Arabic letters separated or bold missing | Missing `<w:bidi/>`/`<w:rtl/>`/`w:cs`/`<w:bCs/>` or reversed string | Store logical UTF-8 + emit all 4 XML tags; check via `docx_rtl.py` |
| Extra blank page after Section Break | Hidden `¶` paragraph mark after break | `Home > Show/Hide (¶)` → select & `Delete` `[uSpujJS95X4]`, `[31eOvDlcv40]` |
| Ribbon completely disappeared | Collapsed by double-clicking tab | Press **`Ctrl+F1`** or uncheck `Collapse the Ribbon` `[5hmgmeph_PY]` |
| Red/blue squiggles under valid words | Wrong proofing language | Select all → status bar Language → set correct locale `[0qncXnuLetQ]` |
| Table overflows page margins | Fixed default width | `Table Tools > Layout > AutoFit > AutoFit Window` `[pQK0fg4EXRQ]` |
| Images jump around text | Default `In Line with Text` | `Picture Format > Wrap Text > Behind Text` / `In Front` `[S-nHYzK-BVg]` |
| `Clear All` wiped finished doc | Cleared formatting at the end | Only modify `Normal` / clear formatting at the **start** `[tenNJ9cyOgw]` |
| Date doesn't update on reopen | Inserted static text | `Insert > Date & Time` → check **`Update automatically`** `[Cwsf4izK6YI]` |
| Header/footer clipped on print | Margins too narrow | `Layout > Margins > Custom Margins` → raise header/footer distance `[SE2br75WMSw]` |
| Word freezes on launch | Corrupt add-in | Run `winword /safe` `[hTyJFEFccU4]` |
| File ballooned to 80 MB | Uncompressed screenshots | `Picture Format > Compress Pictures (150 ppi)` |

---

## 6. Verified Videos & References
- [Advanced Microsoft Word - Formatting Your Document](https://www.youtube.com/watch?v=Fvrtt0h84Mg) (`2,749,053`v, EN)
- [دليلك لتعلم برنامج الكتابة مايكروسوفت وورد من البداية](https://www.youtube.com/watch?v=51l9s_YKN1E) (`8,189,498`v, AR)
- [تعلم برنامج الوورد Microsoft Word 2016](https://www.youtube.com/watch?v=uGCtv6JrqxM) (`1,942,978`v, AR)
- DocxNotebook IDs: `[4IGRP2wPROw]`, `[6iNX-nQi5xs]`, `[bnhksX29HL0]`, `[9IVQbAbeDhk]`, `[uDUbGdVc7gs]`, `[gqf3LQqrtZw]`, `[hTyJFEFccU4]`.
