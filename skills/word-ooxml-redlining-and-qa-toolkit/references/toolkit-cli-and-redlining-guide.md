# Word OOXML Redlining & Executable QA Toolkit Guide (`v2.0.0` Production)

Complete operational manual for `scripts/docx_toolkit/` — cross-platform (Windows PowerShell + Linux/macOS), Python 3.14+ portable OOXML validation, XSD schema checking, tracked-changes redlining verification, and Arabic RTL auditing.

---

## 1. Toolkit Architecture (`scripts/docx_toolkit/`)

| File | Purpose |
| :--- | :--- |
| `brand_dna.py` | Extracts client logo palette, polarity, geometry heuristic, and WCAG AA `>=4.5:1`-verified Word `style_tokens.json` + `brand_dna.json` (Pillow+NumPy or pure-Pillow fallback). |
| `unpack.py` | Safe `.docx`/`.dotx` unzipper blocking Zip Slip, drive-rooted entries & symlinks; optional `--pretty`. |
| `pack.py` | Atomic rezipper stripping ZIP folder entries and storing `[Content_Types].xml` uncompressed (`ZIP_STORED`); optional `--validate`. |
| `validate.py` | Master CLI running XML well-formedness, namespace, ID uniqueness, `.rels`, `[Content_Types].xml`, XSD, whitespace, redlining & Arabic RTL checks. |
| `helpers/__init__.py` | `safe_extract()`, `folder_entries()`, `rezip()`, `opc_target()`, `OOXML_FAMILY`. |
| `helpers/xml_compat.py` | Uses `defusedxml` when installed; falls back cleanly to stdlib `xml.etree`/`minidom` blocking `<!DOCTYPE`/`<!ENTITY` (XXE-safe on Python 3.14+!). |
| `helpers/docx_rtl.py` | Arabic/RTL OOXML auditor checking Presentation Forms hacks, `<w:bidi/>`, `<w:rtl/>`, `w:cs` font, `<w:bCs/>`, `<w:bidiVisual/>`. |
| `validators/base.py` | Shared XML/namespace/ID/reference/content-type/XSD validation & `xml:space="preserve"` repair. |
| `validators/docx.py` | Word-specific checks (deletions, insertions, `paraId`/`durableId`, comment markers, style IDs, RTL) + `--auto-repair`. |
| `validators/redlining.py` | Verifies every text difference against `--original` is wrapped inside `<w:ins>`/`<w:del>`/`<w:moveFrom>`/`<w:moveTo>`. |
| `schemas/` | `39` local offline XSD files (`ISO-IEC29500-4_2016/`, `ecma/fouth-edition/`, `mce/`, `microsoft/`). |
| `requirements.txt` | `lxml>=5.0.0`, `defusedxml>=0.7.1`, `python-docx>=1.1.0`. |

> **Third-Party Attribution:** See root [`NOTICE`](../../../NOTICE) (Apache-2.0 components adapted from Anthropic's office toolkit + ISO/IEC 29500-4:2016 XSD schemas).

---

## 2. CLI Commands (Windows PowerShell & Linux/macOS)

```powershell
# 1. Install optional defusedxml + required lxml / python-docx
pip install -r scripts/docx_toolkit/requirements.txt

# 2. Unpack safely for XML inspection or surgical OOXML editing
python scripts/docx_toolkit/unpack.py contract.docx work_dir
python scripts/docx_toolkit/unpack.py contract.docx work_dir --pretty   # human-readable only

# 3. Pack atomically (strips folder entries, ZIP_STORED [Content_Types].xml) & validate
python scripts/docx_toolkit/pack.py work_dir contract_out.docx --validate

# 4. Full verbose validation
python scripts/docx_toolkit/validate.py contract_out.docx -v

# 5. Diff-based validation + Tracked-Changes Redlining check
python scripts/docx_toolkit/validate.py contract_out.docx --original contract.docx --author "Legal Review" -v

# 6. Auto-repair paraId / durableId / xml:space="preserve" + strict Arabic RTL check
python scripts/docx_toolkit/validate.py report_ar.docx --auto-repair --strict-rtl -v
```

### Exit Codes
- `0` — All enabled checks passed.
- `1` — One or more validation checks failed (or `--strict-rtl` promoted warnings to errors).
- `2` — CLI usage/input/unpack error (missing file, unsupported extension, unsafe ZIP entry).

---

## 3. Tracked Changes / Redlining OOXML Rules

`validators/redlining.py` compares `word/document.xml`, `word/header*.xml`, `word/footer*.xml`, `word/footnotes.xml`, and `word/endnotes.xml`. Dynamic `PAGE`, `NUMPAGES`, and `SECTIONPAGES` cached numbers are normalized to `{PAGE}` etc., so repagination never causes false failures.

| Edit Operation | Correct OOXML Pattern | Broken Pattern (Fails QA!) |
| :--- | :--- | :--- |
| Insert new text | `<w:ins w:id="1" w:author="Name" w:date="2026-12-25T10:00:00Z"><w:r><w:t>new</w:t></w:r></w:ins>` | Editing `<w:t>` without `<w:ins>` |
| Delete existing text | `<w:del w:id="2" w:author="Name" w:date="2026-12-25T10:00:00Z"><w:r><w:delText>old</w:delText></w:r></w:del>` | Using `<w:t>` or `<w:instrText>` inside `<w:del>` |
| Reject another author's `<w:ins>` | Nest `<w:del>` **inside** their `<w:ins>` (keep their author/date/id intact!) | Deleting or editing text inside their `<w:ins>` |
| Restore another author's `<w:del>` | Add a new `<w:ins>` **after** their `<w:del>` | Removing their `<w:del>` element |
| Leading/trailing spaces | `<w:t xml:space="preserve"> text </w:t>` | Missing `xml:space="preserve"` |
| Field inside deletion | `<w:delInstrText>...</w:delInstrText>` | `<w:instrText>` inside `<w:del>` |

### ID & Package Limits Enforced
- `w14:paraId`: hex integer **`< 0x80000000`**
- `w16cid:durableId` / `w16cex:durableId`: **`< 0x7FFFFFFF`** (decimal in `word/numbering.xml`, hex in all other parts)
- `commentRangeStart` / `commentRangeEnd` / `commentReference`: must pair and match `comments.xml` IDs
- `styles.xml`: no duplicate `w:styleId` values introduced vs `--original`
- ZIP hygiene: **zero folder entries** (breaks OneDrive/SharePoint co-editing) and `[Content_Types].xml` stored with `ZIP_STORED`

---

## 4. Arabic / RTL Validator (`helpers/docx_rtl.py`)

| Severity | Condition | Exact Fix |
| :--- | :--- | :--- |
| **ERROR** *(always fails)* | Text contains Arabic Presentation Forms (`U+FB50–U+FDFF`, `U+FE70–U+FEFF`) | Remove `arabic-reshaper`/`python-bidi`/string reversal; store logical UTF-8 Arabic |
| **WARNING** *(error w/ `--strict-rtl`)* | Paragraph >=50% RTL letters missing `<w:bidi w:val="1"/>` | Add `<w:bidi w:val="1"/>` inside `<w:pPr>` |
| **WARNING** *(error w/ `--strict-rtl`)* | Arabic run missing `<w:rtl w:val="1"/>` | Add `<w:rtl w:val="1"/>` inside `<w:rPr>` |
| **WARNING** *(error w/ `--strict-rtl`)* | Arabic run missing `<w:rFonts w:cs="..."/>` | Populate all 4 font slots (`ascii`, `hAnsi`, `cs`, `eastAsia`) |
| **WARNING** *(error w/ `--strict-rtl`)* | Bold Arabic run has `<w:b/>` without `<w:bCs/>` | Emit `<w:bCs/>` so bold applies to Arabic glyphs |
| **WARNING** *(error w/ `--strict-rtl`)* | Table >=50% RTL text missing `<w:bidiVisual/>` | Add `<w:bidiVisual/>` inside `<w:tblPr>` |

---

## 5. Self-Test Recipe
```powershell
python -m py_compile scripts/docx_toolkit/*.py scripts/docx_toolkit/helpers/*.py scripts/docx_toolkit/validators/*.py templates/word_rtl_report.py
python templates/word_rtl_report.py --lang ar --out "$env:TEMP\test_ar.docx"
python scripts/docx_toolkit/validate.py "$env:TEMP\test_ar.docx" -v
```
