# word-docs-orchestrator — Architecture, Parity & Verified Videos (`v1.1.0` Experimental)

Reference playbook for routing and architecting **Microsoft Word (`.docx`)** and **Google Docs** deliverables across English, Arabic RTL, and bilingual enterprise teams.

---

## 1. Platform Selection Matrix: Word `.docx` vs. Google Docs

| Decision Criterion | Microsoft Word (`.docx` / M365) | Google Docs / Docs API | Recommended Choice |
| :--- | :--- | :--- | :--- |
| **Long Regulated Documents (80–500+ pp)** | Strong (Styles, Master/Subdocs, Cross-refs, Captions) | Degrades past ~100–150 pages with heavy images/tables | **Word `.docx`** |
| **Real-Time Multi-Author Co-Editing** | Good via OneDrive/SharePoint (occasional lock conflicts) | Best-in-class simultaneous live cursors & comment threads | **Google Docs** |
| **Mail Merge from Excel** | Native `Mailings > Start Mail Merge` + Word fields | Via Apps Script `makeCopy` / add-on | Word (desktop) / Docs (cloud) |
| **Mixed Portrait + Landscape Sections** | Native `Section Break (Next Page)` | Supported (`Apply to this section` / API section breaks) | Both — test export |
| **Complex Arabic RTL + Mixed EN/AR Contracts** | Gold standard (`<w:bidi/>` + `cs` fonts + `A4`) | Good web editor, PDF export occasionally shifts tables | **Word `.docx`** for print-critical |
| **Programmatic Generation (Headless)** | `python-docx` + `lxml` (zero Office license needed) | Google Docs API v1 `batchUpdate` or Apps Script | Match hosting stack |
| **Track Changes & Legal Redlining** | Industry standard (`Compare Documents`, legal blackline) | `Suggesting` mode (simpler revision model) | **Word `.docx`** |

---

## 2. Official File & Platform Limits

| Platform / API | Official Practical Limit | Mitigation Strategy |
| :--- | :--- | :--- |
| **Word `.docx` file size** | `32 MB` text (`512 MB` total w/ media) | Compress images (`150–220 ppi`) or link externally |
| **Google Docs text limit** | `1.02 million` characters (~500k–600k words) | Split annual handbooks into volume files |
| **Google Drive → Docs conversion** | `50 MB` max `.docx` import size | Strip raw TIFF/uncompressed PNGs before uploading |
| **Apps Script runtime** | `6 min / execution` | Batch 20–40 docs/run, resume via `PDF_URL` column |
| **Docs API write quota** | Rate-limited per user/project per minute | Batch edits inside a single `documents.batchUpdate` call |
| **Mail Merge Word + Outlook** | ISP/Exchange throttling (`~300–500` bursts) | Stagger batches via Power Automate or transactional SMTP |

---

## 3. Microsoft Word ↔ Google Docs Feature Parity Table

| Capability | Microsoft Word (M365) | Google Docs | Migration Trap |
| :--- | :--- | :--- | :--- |
| Heading / TOC | `Home > Styles > Heading 1–3` + `References > TOC` | `Format > Paragraph styles` + `Insert > Table of contents` | Manual bold text vanishes from TOC |
| Page Setup / Paper | `Layout > Size > A4 / Letter` | `File > Page setup > A4 / Letter` | US `Letter` clips bottom row on `A4` printers |
| Orientation Mix | `Layout > Breaks > Section Break (Next Page)` | `Format > Page orientation > This section` | Forgetting to unlink header/footer |
| Headers / Footers | `Different First Page` + `Different Odd & Even` | `Different first page` + section headers | Floating logos shift during round-trip |
| Dynamic Fields | `PAGE`, `NUMPAGES`, `REF`, `DATE`, `SEQ` | Native page number chips (no arbitrary `SEQ` math) | Word `SEQ`/`IF` fields flatten on import |
| Tracked Edits | `Review > Track Changes` + `Compare` | `Suggesting` mode + `Version history` | Complex Word comments may flatten |
| Comments / Mentions | `@mention` M365 notification | `@mention` Google Drive / smart chips | External guest access blocks mentions |
| RTL Direction | `<w:bidi/>` (para & section) + `<w:bidiVisual/>` (table) | `Format > Text direction > Right-to-left` | Always visually inspect exported PDF |

---

## 4. Bilingual Intake & Pre-Flight Quality Gate

### Compact 6-Point Pre-Build Checklist
1. Platform (`Word .docx` / `Google Docs` / both) & existing template?
2. Output language, RTL/LTR/BiDi direction, paper (`A4` vs `Letter`), numerals (`0-9` default)?
3. Document type, target length, mixed Portrait/Landscape sections, TOC / List of Tables?
4. Dynamic data source (`Excel`, `Google Sheets`, `JSON`, CRM) & batch count?
5. Brand kit (`fonts`, primary/accent HEX, logo, header/footer copyright & confidentiality)?
6. Output formats (`.docx`, `.pdf`, `PDF/A`, draft redline vs locked final)?

### Pre-Delivery Checklist (Pass All Before Shipping)
- [ ] Zero manual fake headings (`Heading 1–3` drive Navigation Pane + TOC).
- [ ] Explicit `A4` (`8.27×11.69"`) or `Letter` (`8.5×11"`) set on **every** section.
- [ ] Running header/footer suppressed on cover page (`different_first_page_header_footer = True`).
- [ ] Dynamic `PAGE`/`NUMPAGES` fields updated (`Ctrl+A`, `F9`) — zero stale page counts.
- [ ] Arabic RTL text flows naturally with connected glyphs (zero reversed strings or detached letters).
- [ ] Every table has `tblHeader` repeating row, soft horizontal rules only, and generous cell padding.
- [ ] Final PDF opened and inspected page-by-page (no orphan headings, blank trailing pages, or clipped wide tables).

---

## 5. Top Verified YouTube Videos (`138` total: `65` EN / `73` AR)

*All URLs and integer view counts verified verbatim from `data/research_catalogs/word-docs-agent-skills_youtube_catalog.csv`:*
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

**Cross-Repo Links:** Use `excel-agent-skills` for Excel source hygiene, `outlook-gmail-agent-skills` for safe email dispatch, and `publisher-design-agent-skills` for CMYK/bleed flyers.
