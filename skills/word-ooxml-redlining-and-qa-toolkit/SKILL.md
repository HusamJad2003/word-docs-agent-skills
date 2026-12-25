---
name: word-ooxml-redlining-and-qa-toolkit
description: Executable docx_toolkit CLI for Brand DNA, unpack/pack, XSD, Tracked-Changes redlining, and Arabic RTL QA.
---

# word-ooxml-redlining-and-qa-toolkit *(v2.1.0)*

Cross-platform **Python 3.14+ OOXML & Brand DNA toolkit** (`scripts/docx_toolkit/`) for logo-to-Word style tokens, safe unpacking/packing, **ISO/IEC 29500-4 XSD validation**, **redlining verification**, and **Arabic RTL auditing**.

## CLI Workflow (Windows PowerShell + Linux/macOS)
```powershell
python scripts/docx_toolkit/brand_dna.py logo.png --name "Client" --out-dna brand_dna.json --out-styles style_tokens.json
python templates/word_rtl_report.py --lang ar --brand-json style_tokens.json --logo logo.png --out out.docx
python scripts/docx_toolkit/unpack.py input.docx work_dir
python scripts/docx_toolkit/pack.py work_dir output.docx --validate
python scripts/docx_toolkit/validate.py output.docx -v
python scripts/docx_toolkit/validate.py output.docx --original orig.docx --author "Reviewer" -v
python scripts/docx_toolkit/validate.py output.docx --auto-repair --strict-rtl -v
```

## Hard Brand, Redlining & Packaging Guards
- **Brand DNA:** Extract palette via `brand_dna.py` (WCAG AA `>=4.5:1` checked; Pillow+NumPy or pure-Pillow fallback) so generated docs never fall back to stock Word blue.
- **Redlining:** Never edit another author's `<w:ins>`/`<w:del>` in place. Reject insertions by nesting `<w:del>` inside `<w:ins>`; restore deletions by adding `<w:ins>` **after** `<w:del>`. Use `<w:delText>`/`<w:delInstrText>` inside `<w:del>` and preserve `xml:space="preserve"`.
- **ZIP Hygiene:** Strip folder entries and store `[Content_Types].xml` with `ZIP_STORED` via `pack.py` (safe for OneDrive/SharePoint co-editing).
- **Arabic RTL Gate:** `docx_rtl.py` hard-fails Presentation Forms (`U+FB50–U+FDFF`, `U+FE70–U+FEFF`); `--strict-rtl` fails missing `<w:bidi/>`, `<w:rtl/>`, `w:cs`, `<w:bCs/>`, or `<w:bidiVisual/>`.

## Reference
- [toolkit-cli-and-redlining-guide.md](./references/toolkit-cli-and-redlining-guide.md) — Module map, XXE-safe `xml_compat`, redlining XML patterns & exit codes.
