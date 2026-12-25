# word-docs-orchestrator — Brand DNA, Context Matrix, Parity & Verified Videos (`v2.1.0` Production)

Reference playbook for routing and architecting **Microsoft Word (`.docx`)** and **Google Docs** deliverables across English, Arabic RTL, and bilingual enterprise teams. Distilled from **DocxNotebook (`678` playbook sources across 3 parts; `817/825` ready in DB = `99.0%`)** + **`138` verified YouTube videos (`65` EN / `73` AR)**.

---

## 1. Brand DNA & 5 High-Impact Executive Document Questions

### Step 0 — Silent Auto-Inference (Confirm in 1 Line)
Auto-infer from user prompt/files and confirm in **one crisp line**:
> *"Assuming: Arabic RTL (`<w:bidi/>`) / English LTR, `A4`, WCAG AA (`>=4.5:1`), `Segoe UI`/`Arial` — tell me if anything differs."*

### Step 1 — Mandatory Brand DNA Inspection (Zero Blind Word Blue!)
When the user supplies a logo or brand asset:
1. **Visual Inspection:** Inspect the logo with `read_file` vision (geometry, stroke weight, sharp vs rounded corners, dark vs light polarity, bilingual lockup).
2. **Automated Extraction:**
   ```powershell
   python scripts/docx_toolkit/brand_dna.py logo.png --name "Client" --out-dna brand_dna.json --out-styles style_tokens.json
   python templates/word_rtl_report.py --lang ar --brand-json style_tokens.json --logo logo.png --out report_ar.docx
   ```
3. **Guaranteed Checks:** `brand_dna.py` validates WCAG AA (`>= 4.5:1`) for heading inks, `table_header_text` on `table_header_bg`, `body_ink` on `#FFFFFF`/zebra/callout, and `muted_ink` on `#FFFFFF`/zebra — with `pillow+numpy` or pure-Pillow fallback.

### Step 2 — 5 High-Impact Executive Questions
1. **Reader Decision & Skepticism:** What concrete decision/approval must this document trigger, and what is the reader's #1 objection or audit question?
2. **Brand Logo & Identity:** Do you have a logo, brand guideline, or target visual vibe (plus 1 template cliché to avoid)?
3. **Register & Authority:** Which document archetype applies — Board Report, Legal Contract, Technical Tender (RFP), SOP Manual, or Academic Thesis?
4. **Real Evidence & Data Assets:** What verified tables, Excel/Sheets datasets, appendices, or citations exist? *(Zero fabricated metrics!)*
5. **Redline, Governance & Print Risk:** Are Track Changes (`--author` + `--original`), password/anti-copy rules, Booklet folding, or PDF/A archival required?

---

## 2. Context Adaptation Matrix (5 Enterprise Archetypes)

| Archetype | Structure & Register | Visual Grammar & Density | Governance / QA Focus | Banned Clichés |
| :--- | :--- | :--- | :--- | :--- |
| **Board Report** | Executive summary first (pyramid), KPI appendix (Landscape section), clear decision box | Brand banner cover, crisp callout (`3 pt` side rule), spacious whitespace, clean horizontal-rule tables | Dynamic `PAGE/NUMPAGES`, PDF export visual scan, WCAG AA | Walls of dense text, rainbow tables, stock Word `#4472C4` blue |
| **Legal Contract** | Numbered clauses, definitions, recitals, signature blocks, cross-references | Restraint monochrome + subtle brand accent rule, generous margins, serif or clean sans (`10.5 pt`) | `RedliningValidator` (`--author`/`--original`), zero untracked edits, locked final | Decorative icons, floating textboxes, missing `<w:bidi/>` in AR clauses |
| **Technical Tender (RFP)** | Compliance matrix, executive proposal, scope/schedule, BoQ/pricing, CV annexes | Structured tables (`tblHeader` + `cantSplit`), Landscape annexes, Brand DNA headers, zero orphan headings | `AutoFit`, TOC updated (`Ctrl+A` → `F9`), Excel BoQ formula hygiene | Unnumbered pages, mismatched BoQ totals, missing cover/version stamp |
| **SOP Manual** | Purpose/Scope, Roles, numbered procedure steps, escalation & exception table, revision log | Checklists, warning/note callouts, high scannability, consistent `Heading 1–3` | Version History, `Restrict Editing` / read-only Google Docs, owner/review date | Prose paragraphs hiding steps, hardcoded screenshots with stale UI |
| **Academic Thesis** | Cover, Roman front matter (`i, ii`), TOC/List of Tables, chapters (`1, 2, 3`), Bibliography | Strict MLA/APA or university style (`Normal` `12 pt` / Arabic `14–16 pt`), `1.5–2.0` spacing, Hanging Indent | `Section Break` numbering reset, Footnotes/Captions/Index, `PDF/A` | Manual TOC page numbers, mixed font families, raw URLs breaking lines |

---

## 3. Visual Polish & Pre-Delivery Craft Gate (Pass All Before Shipping)

1. [ ] **Zero Default Word Blue:** All headings, banner, table header fill/ink, zebra tint, and callouts derive from `style_tokens.json` or intentional brand palette (`WCAG AA >= 4.5:1`).
2. [ ] **Clean Cover Hierarchy:** Cover suppresses running header/footer (`Different First Page`), logo preserves aspect ratio and LTR/RTL edge anchor.
3. [ ] **Pagination Hygiene:** `widow_control = True`, `keep_with_next = True` on all headings, `Section Break (Next Page)` for Landscape annexes, zero stray blank pages (`Show/Hide ¶`) `[31eOvDlcv40]`.
4. [ ] **Table Craft:** `AutoFit`, `<w:tblHeader/>` repeat row, `<w:cantSplit/>` body rows, clean horizontal rules only (zero heavy black cages).
5. [ ] **Semantic TOC & Fields:** `Heading 1–3` drive TOC (`Update entire table`) `[9IVQbAbeDhk]`; dynamic `PAGE`/`NUMPAGES` updated (`Ctrl+A`, `F9`).
6. [ ] **Arabic RTL Integrity:** Logical UTF-8 + `<w:bidi/>` + `<w:rtl/>` + `w:cs` + `<w:bCs/>` + `<w:bidiVisual/>` (zero Presentation Forms!).
7. [ ] **Automated OOXML QA:** `python scripts/docx_toolkit/validate.py <out.docx> --strict-rtl -v` exits `0` (add `--author` + `--original` for redlines).
8. [ ] **Visual PDF Inspection:** Export PDF and inspect every page visually for clipping, orphans, and RTL shaping `[lNVzM-ChTwc]`.

---

## 4. Platform Selection Matrix: Word `.docx` vs. Google Docs

| Decision Criterion | Microsoft Word (`.docx` / M365) | Google Docs / Docs API | Recommended Choice |
| :--- | :--- | :--- | :--- |
| **Long Regulated Documents (80–500+ pp)** | Strong (Styles, Captions, Index, Table of Authorities) | Degrades past ~100–150 pages with heavy media | **Word `.docx`** |
| **Real-Time Multi-Author Co-Editing** | Good via OneDrive/SharePoint (watch ZIP folder entries!) | Best-in-class live cursors, Suggesting & comments | **Google Docs** |
| **Mail Merge from Excel** | Native `Mailings > Start Mail Merge` + Word fields | Via Apps Script `makeCopy` or add-on | Word (desktop) / Docs (cloud) |
| **Mixed Portrait + Landscape Sections** | Native `Section Break (Next Page)` | `Format > Page orientation > Selected content` | Both — verify PDF export |
| **Complex Arabic RTL + Mixed EN/AR Contracts** | Gold standard (`<w:bidi/>` + `w:cs` + `<w:bCs/>` + `A4`) | Good web editor; PDF export can shift RTL tables | **Word `.docx`** for print-critical |
| **Programmatic Generation (Headless)** | `python-docx` + `lxml` + `scripts/docx_toolkit/` | Docs API v1 `batchUpdate` or Apps Script | Match hosting stack |
| **Track Changes & Legal Redlining** | Gold standard (`Compare`, `RedliningValidator`) | `Suggesting` mode + `Tools > Compare documents` | **Word `.docx`** |
| **Booklets & CMYK Print Prep** | Native `Disposition livre` / Book fold (`4×n` pages) | Not supported natively | **Word `.docx`** |

---

## 5. Official File, App & Platform Limits (Verified from Sources)

| Platform / Feature | Official Limit / Default | Mitigation / Notes |
| :--- | :--- | :--- |
| **Word `.docx` file size** | `32 MB` text (`512 MB` total w/ media) | Compress images (`150–220 ppi`) |
| **Word Clipboard History** | `24` items `[-guGZ9nAzCY]` | Paste/clear before heavy bulk edits |
| **Word Quick Table Grid vs Dialog** | `8×10` grid; max **`63` columns** in `Insert Table` `[TgxrGcawtEE]` | Use Landscape section for >10 cols |
| **Word Zoom / Recent Docs / Outline** | `10%–500%` zoom `[AURyaIw8ZuM]`; `50` recent docs `[5hmgmeph_PY]`; `Level 1–9` outline `[94RvmHLWj18]` | Standard corporate defaults |
| **Word Copilot Image Credits** | `60` monthly credits `[GsX_rcHG_yo]` (plan-dependent) | Reserve for hero visuals |
| **Google Docs text limit** | `1.02 million` characters | Split large handbooks into volumes |
| **Google Drive → Docs `.docx` convert** | `50 MB` max import size | Strip uncompressed TIFF/PNGs before upload |
| **Google Apps Script runtime** | `6 min / execution` `[IDG2IRjtRLg]` | Chunked resume at `240s` via `PDF_URL` |
| **Google Drive free storage / Trash** | `15 GB` free `[urlG0Hr4frk]`; `30-day` Trash retention `[G5B6ksOKlYI]` | Archive exports regularly |
| **Gemini Active Scheduled Tasks** | `10` active tasks `[ntVTAaHL5KM]` | Consolidate recurring briefings |
| **ID Card Photo Standard (Mail Merge)** | `700 × 700 px` `[ddVHWEf-JrQ]` | Resize batch portraits uniformly |

---

## 6. Microsoft Word ↔ Google Docs Full Feature Parity Matrix

| Capability | Microsoft Word (M365) | Google Docs (Workspace) | Video IDs / Trap |
| :--- | :--- | :--- | :--- |
| Quick New Doc | `winword` / Search | `docs.new` / `doc.new` | `[VItJVqSjE2A]`, `[aZH9ULA_l8Y]` |
| Heading / TOC | `Home > Styles > Heading 1–3` + `References > TOC` | `Format > Paragraph styles` + `Insert > Table of contents` | `[gxTNbc5WkSQ]`, `[9IVQbAbeDhk]` |
| Footnotes / Endnotes | `References > Footnotes` | `Insert > Footnote` (`Ctrl+Alt+F`) | `[T9_Wh_RhTek]`, `[-Ro9YQbRnL4]` |
| Captions / Index / Legal Authorities | `References > Captions / Index / Table of Authorities` | Manual captions only; no native Index/TOA | `[0Rf0WwsojHw]`, `[s9nuzgm-dSM]`, `[0YH6sg_yCTk]` |
| Orientation Mix | `Layout > Breaks > Next Page` + Orientation | `Format > Page orientation > Selected content` | `[4IGRP2wPROw]`, `[KlDcHW7gjR4]` |
| Headers / Footers & Numbering | `Different First Page` + unlink `Link to Previous` | `Different first page` + section headers | `[f4iOj96PoRg]`, `[HxGZmd_0DZI]` |
| Watermarks | `Design > Watermark` (`Semitransparent`/`Washout`) | `Behind text` image or Drawing | `[uDUbGdVc7gs]`, `[HQkjQtPq_4w]` |
| Mail Merge | `Mailings > Start Mail Merge` + Excel `.xlsx` | Apps Script `makeCopy` / add-ons | `[rGG-In7PAEk]`, `[HOX-Q2sP2B8]` |
| Fillable Forms | `Developer > Content Controls` + `Restrict Editing` | `Insert > Dropdown` or `Google Forms` | `[lPmMaNM5rjk]`, `[mRTQxVauzr0]`, `[NTGh0fZjNkU]` |
| Live Tables / Charts | `Insert > Object > Excel Worksheet` / Linked Excel | Paste from Sheets + `Link to spreadsheet` | `[1_0xrMwcHUU]`, `[_XHItk9wxb8]` |
| AI Drafting & Images | `Copilot` + `Generate an image` | `Gemini` side panel (`Alt+I`, `Help me visualize`) | `[VIcdR9Enf8c]`, `[GsX_rcHG_yo]` |
| Voice Typing | `Dictate` | `Tools > Voice typing` (`Ctrl+Shift+S`) | `[jD1Qntocbrs]`, `[qyM7mKiNkhk]` |
| eSignature | Add-ins / Adobe / DocuSign | `Insert > eSignature` (Workspace) | `[dBI-5-ReqOk]` |
| Protection / Anti-Copy | `Encrypt with Password` / `Restrict Editing` | `Share > Settings` disable download/copy/print; `/copy` URL | `[AjncOaA370M]`, `[bUMwGPQEdlI]`, `[aZH9ULA_l8Y]` |
| Version History | `File > Info > Version History` | `File > Version history > See version history` | `[Cw6a3b5QoAs]`, `[4c0fn40-gyQ]` |
| Tracked Edits / Compare | `Review > Track Changes` + `Compare` | `Suggesting` mode + `Tools > Compare documents` | `[s2btCRsvBtI]`, `[JoYObjD-YSE]` |
| Scripting / Macros | `VBA` / `Record Macro` (`View > Macros`) | `Google Apps Script` (`Extensions > Apps Script`) | `[SufK3GDXRgU]`, `[NI7kKWzwcHc]` |
| RTL Direction | `<w:bidi/>` + `<w:rtl/>` + `<w:bidiVisual/>` | `Text direction > Right-to-left` / `setRightToLeft(true)` | `[uGCtv6JrqxM]`, `[v6gDpcBnCnQ]` |

---

## 7. Top Verified YouTube Videos (`138` total: `65` EN / `73` AR)

*Verbatim from `data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv`:*
- [Mail Merge from Excel to Microsoft Word](https://www.youtube.com/watch?v=mFqCvTOpOL0) — *Technology for Teachers and Students* (`3,755,133`v, EN)
- [Advanced Microsoft Word - Formatting Your Document](https://www.youtube.com/watch?v=Fvrtt0h84Mg) — *Technology for Teachers and Students* (`2,749,053`v, EN)
- [How to Mail Merge in Word, Excel & Outlook](https://www.youtube.com/watch?v=_Efb_oMgxEs) — *Kevin Stratvert* (`2,441,817`v, EN)
- [Word Full Course Tutorial](https://www.youtube.com/watch?v=oTX-rINkrJc) — *Learn Skills Daily* (`497,162`v, EN, `77` ch)
- [How To Use Google Gemini To Create a Google Sheets Dashboard](https://www.youtube.com/watch?v=zkGoagGpeuY) — *AIC Certified Accountants* (`436,273`v, EN)
- [دليلك لتعلم برنامج الكتابة مايكروسوفت وورد من البداية](https://www.youtube.com/watch?v=51l9s_YKN1E) — *Nology - نولوجي* (`8,189,498`v, AR)
- [تعلم برنامج الوورد Microsoft Word 2016 - الشرح المختصر](https://www.youtube.com/watch?v=uGCtv6JrqxM) — *Boodolf* (`1,942,978`v, AR)
- [شرح برنامج وورد كاامل بكل سهولة - How to use Word 2023](https://www.youtube.com/watch?v=dxq8lPcmwyk) — *جيل تكس - Geel Techs* (`1,097,107`v, AR)
- [تعلم برنامج الوورد بكل سهوله للمبتدئين في 20 دقيقه](https://www.youtube.com/watch?v=xFKGAyou5jo) — *Mohamed Qonswa* (`934,911`v, AR)
- [شرح الورد word كامل بالعربي للمبتدئين من الهاتف](https://www.youtube.com/watch?v=MN-LDrbpkOU) — *كيف؟* (`871,751`v, AR)

**Cross-Repo Links:** Pair with `excel-agent-skills` (data hygiene), `outlook-gmail-agent-skills` (safe mail dispatch), and `publisher-design-agent-skills` (CMYK print/bleed).
