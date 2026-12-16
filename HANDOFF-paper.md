# Handoff: IFRS 18 paper for Saher Distributors Limited (16 Dec 2026)

## What was done
Analysis paper for the CFO of Saher Distributors Limited (fictional; listed on PSX; 30 June year end) on IFRS 18 *Presentation and Disclosure in Financial Statements*. **Status: FINAL.**

- **Final deliverable:** `Paper/ifrs18-paper-final.docx` (16 pages, A4, 20 tables). Built from `Paper/ifrs18-paper-v8.md`; the only change is the status line.
- **Drafts:** `Paper/ifrs18-paper.md` (v1) and `ifrs18-paper-v2.md` … `v8.md`. Each is a separate file; none was overwritten.
- **Sources (local copies):** `sources/`
  - SECP S.R.O. 2444(I)/2025
  - ICAP *Reports of the Boards 2025*
  - KPMG Pakistan newsletter, Oct–Dec 2025
  - IASB IFRS 18 Project Summary and Effects Analysis
  - ChatGPT's independent review of v4 (PDF)
- **Location rule:** save paper files in `IFRS-18-Transition/Paper`. The repo also has `Deck/` and `Manual/` folders, both empty when last checked.

## Key results (FY2026 figures, Rs m)
- **Dates:** first IFRS 18 year is **1 Jul 2027 – 30 Jun 2028**. FY2027 (to 30 Jun 2027) is restated as the comparative. The first IFRS 18 quarter ends **30 Sep 2027**.
- **Operating profit:** 1,845 → **1,665**. Interest income (140) and dividend income (40) move to investing.
- **Restated statement of profit or loss:** 1,665 + investing 255 (140 + 40 + 75 associate) = **1,920**; less financing 410 = **PBT 1,510** (unchanged); profit for the year **1,060**.
- **EBITDA:** 2,145 → **1,965**. Covenant ratio (EBITDA ÷ 410 finance costs) 5.23× → **4.79×**, against a minimum of 4.0×. Headroom falls from 505 to 325.
- **Cash flow (IAS 7):**
  - The indirect method now starts from operating profit 1,665.
  - Interest paid (395) moves to financing; interest received (135) and dividends received (40) move to investing.
  - Operating cash flow +220, investing +175, financing −395; net nil.
- **Adjusted profit after tax:** presumed to be a management-defined performance measure (MPM). The paper's illustrative figure is 1,038.7, using an assumed 29% tax rate.

## CFO (user) decisions — marked in square brackets in the paper
1. **WPPF and WWF (70):** treated as employee costs in the operating category, not income tax, because no tax accounts are being prepared for now. They are included in the employee-benefits note (1,150 + 70 = 1,220). This is provisional until the auditor agrees.
2. **EBITDA:** formula unchanged (operating profit + D&A), applied to the IFRS 18 operating profit, because IFRS 18 is treated as a presentation change for the Board. On that basis EBITDA matches IFRS 18.118(b), so it is not an MPM (provisional, for CFO confirmation).
3. **Items the user chose to leave in "Could not verify":**
   - Basis for Conclusions (paywalled)
   - early adoption in Pakistan
   - running-finance interest
   - WPPF/WWF treatment under IAS 19 and ICAP guidance
   - Fourth Schedule to the Companies Act 2017
   - ICAP adoption-status page (still times out)
   - tax rate on the vehicle gain
   - covenant wording
   - expense split by function line

## Verified sources (cite style: (IFRS 18.xx), (IAS 7.xx), (Body, *Title*, p. x))
- IFRS 18 (ifrs.org 2026 HTML edition). Every paragraph cited was read word for word, including 47–75, 83, 117–125, B25–B26, B42, B53(a), B60(a), B65, B119, B141, C1–C8 and all of B6–B29.
- IAS 7.18(b), 20, 33A, 34A–34D and 64, read word for word.
- SECP S.R.O. 2444(I)/2025, dated 12 Dec 2025, p. 1. Downloaded by the user from the SECP page, and the link was confirmed.
- ICAP, *Annual Report 2025 – Reports of the Boards*, pp. 162–163.
- IASB, *Project Summary: IFRS 18*, April 2024, p. 2.
- KPMG Taseer Hadi & Co., newsletter Oct–Dec 2025, p. 12 (second source).

## Grading
- **Self-grade of v8:** 47.5/50 (9.5 in each of Accuracy, Application, Citations, Usefulness and Clarity).
- **ChatGPT's independent review of v4:** 8/10. v5 addressed its points.

## Tooling notes for the next session
- **Blocked or failing:**
  - The SECP site and eur-lex block the tools.
  - The in-app browser can't open ifrs.org.
  - The ICAP adoption-status page times out.
- **What works:**
  - WebFetch on ifrs.org HTML pages, read at character offsets (it returns about 40k characters at a time).
  - Local PDFs are read visually in the browser pane.
- **Not available:** Python, Node and pandoc are missing. Word COM is available.
- **Converter:** the .docx was made with a PowerShell + Word COM script, `md2docx.ps1`, in the session scratchpad. The scratchpad may be cleared, so copy the script into the repo if you need it again.
