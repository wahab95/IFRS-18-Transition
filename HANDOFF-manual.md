# Handoff: IFRS 18 transition manual (16 Dec 2026, session 2)

## Status
Manual drafted, graded and converted to Word. **Current version: v6. Not yet marked final by the user**, so it stays Markdown-first.

- **Files (all in `Manual/`):**
  - v6 Markdown: `ifrs18-manual-v6.md`
  - v6 Word: `ifrs18-manual-v6.docx`: 14 pages, 15 tables, 4,027 words by Word's count.
  - Earlier versions: `ifrs18-manual.md` (v1), `-v2.md` … `-v5.md`. None was overwritten.
- **Chat transcript:** `IFRS18-manual-chat-transcript.pdf` (17 pages).
- **Converter:** `tools/md2docx.ps1`. Usage: `-In <md> -Out <docx> [-Pdf <pdf>]`. It runs through Word COM. Turn `- [ ]` into `- ☐` before converting.

## Key decisions and facts
- **Source paper.** The user's brief named `Paper/ifrs18-paper.md`, but that file is the v1 draft. The manual follows **v8**, the source of the final .docx. v1 and v8 have identical figures, categories and dates.
- **Structure of v6.**
  - Parts 0–8 follow the brief's order: timetable, mapping, restatement, notes, cash flow, quarterly reports, checklist, glossary.
  - Appendix A: statement of financial position, changes in equity, and the notes index.
  - Appendix B: data Saher must supply.
  - Appendix C: cross-check against paper v8.
  - Then References and "Could not verify".
- **Steps.** 25 steps, each with an Owner, an Input and an Output. Part 7 has a table of preparer, reviewer and evidence.
- **Word count.** Whitespace count 3,873; strict `\w+` token count 4,498. ChatGPT counts about 12% higher than the whitespace count. **Keep the strict count ≤ 4,500.**
- **Fuller C3 reconciliation.** The manual's IFRS 18.C3 reconciliation lists every line; the paper's Section 6.4 shows only the lines that change. The figures are identical, and the manual says so.
- **Citation style matches the paper:**
  - standards: (IFRS 18.xx), (IAS 7.xx);
  - SECP: (SECP, *S.R.O. 2444(I)/2025*, p. 1);
  - ICAP: (ICAP, *Annual Report 2025 – Reports of the Boards*, pp. 162–163);
  - the paper: (Paper, Section x).
- **Paragraphs read word for word on ifrs.org this session** (beyond the paper's list):
  - IFRS 18.5, 23–24, 42, 82, 84, 96–132, B26(a), B120(a), C4–C7;
  - IAS 34.10, 16A, 20;
  - IAS 8.30–31 (IAS 8 is now titled *Basis of Preparation of Financial Statements*);
  - IAS 28.18 (Saher is not eligible for the C7 fair-value option).

## Grades
- **Claude's self-grade.** v1 40/50 → v4 44 → v5 47.5 → v6 47.5 (9.5 in each area), with the A.2 wording fix applied after grading.
- **ChatGPT's review of v5:** 7.8/10, saved as `sources/IFRS18 Tranisition MANUAL_Review by Chat GPT_1.pdf`. It compared against paper v6 because it couldn't find v8. All its valid points are fixed in v6.

## Open items (need Saher, the auditor or the user)
1. **Data from Saher (Appendix B):**
   - B.1 loan covenant wording (Treasurer);
   - B.2 expense split by function line, and the WPPF/WWF split of the 70 (Financial Controller);
   - B.3 filing deadlines (Company Secretary);
   - B.4 FY2027 balance sheet and maturity schedule;
   - B.5 tax rate on the vehicle gain.
2. **Auditor's view** on three judgements: running-finance interest as financing, WPPF/WWF as employee costs, and leaving the nature note out of quarterly reports.
3. **Not reachable this session:**
   - the IFRS 18 Basis for Conclusions (paywalled);
   - the Companies Act 2017 (SECP returns 403; pakistancode and na.gov.pk give certificate errors);
   - the PSX regulations PDF (downloaded, but not text-readable).
4. **User actions:**
   - Give ChatGPT `Paper/ifrs18-paper-v8.md` together with manual v6 for a definitive re-grade.
   - Say when the manual is final. The brief says Markdown until then.
   - Decide whether the paper's Section 6.4 should be expanded to every line, to match IFRS 18.C3.
5. **Deck folder:** `Deck/` is still empty. That may be the next deliverable.

## Tooling notes
- **Works:**
  - the web-fetch agent on ifrs.org HTML pages, reading at character offsets;
  - Word COM;
  - `mcp__ccd_session_mgmt__export_transcript` for chat exports.
- **Does not work:**
  - the Read tool can't render PDFs (pdftoppm is missing);
  - the browser pane can open local PDFs only for the user to view.
- **Missing:** Python, Node and pandoc.

The earlier handoff for the CFO paper is in `HANDOFF-paper.md`.
