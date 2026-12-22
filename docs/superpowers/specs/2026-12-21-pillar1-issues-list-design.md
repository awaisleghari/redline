# Pillar 1 — PR 2 of 3: One-Click Issues List Export (`.docx` & `.csv`), PDF Appendix & Independent Checker Gate

> **Status:** Implemented & verified on branch `pillar1/issues-list-export`. **Export menu & PDF appendix toggle UI handed off to Claude** (which is reworking the workspace UI on a separate branch).
> **Base:** `origin/main` at commit `4712451` (after **PR #61** merged).
> **Owner's design rules (2026-12-21):**
> - Downloaded Word and PDF redlines remain **100% clean by default** (never append extra partner summaries automatically).
> - Offer Issues List as a **separate downloadable artifact** (`.docx` & `.csv`), plus an **optional, off-by-default** *"Append Legal Insights summary after the last page"* toggle for internal partner PDF packets.
> - **Zero generative AI / LLM APIs**, **`$0` added server compute**, **100% in-browser**, **strict Producer/Checker independence** (exported `.docx`/`.csv` files are withheld unless the independent Checker proves zero invented wording and valid structure).

---

## 1. Plain-English Summary

Associates currently spend 1–2 hours copy-pasting material redlines into a Word or Excel "Issues List" table for partner/client review. PR 2 automates that entirely in the browser using PR 1's deterministic `LegalInsightsReport`:

1. **Clause-Level Issues List (`issues-list.ts`):** Groups changed blocks sharing the same `clauseLabel` into one clean row (joining multiple blocks with `\n`, even across intervening unchanged paragraphs), tags each row using PR 1's findings (`Dollar Figure`, `Percentage / bps`, `Deadline / Time`, `Date`, `Ratio / Multiplier`, `Defined Term`, `Defined-Term Ripple`, `Broken Cross-Ref`, `Shifted Cross-Ref`, `Substantive Edit`, `Punctuation / Spacing`), and lets users choose **`All changes`** or **`Material changes only`** (skipping punctuation, spacing, and capitalization-only noise while keeping currency, math/comparison operator, and sign edits).
2. **Landscape Word Issues List (`issues-list-docx.ts`):** Clean, print-ready landscape `.docx` (`15840×12240` twips) with cover header, repeating 5-column header row (`Item # | Clause & Page | Summary of Change (Redlined) | Category Tags | Client / Counsel Response`), and Litera colors (zero `<w:ins>`/`<w:del>`). Schema-validated by Microsoft's Open XML SDK in `npm run test:schema`.
3. **Spreadsheet Issues List (`issues-list-csv.ts`):** UTF-8 BOM RFC-4180 `.csv` ready for Excel & Google Sheets (`Item #,Clause,Page,Original,Modified,Category Tags,Status / Client Notes`) with OWASP formula-injection neutralization (leading whitespace/`=`, `+`, `-`, `@`, `\t`, `\r`, and embedded line-start formulas).
4. **Optional PDF Partner Summary Appendix (`pdf-appendix.ts`):** Opt-in helper `appendInsightsAppendixToPdf(pdfBytes, report, meta)` that appends a clean Legal Insights summary after the last page of any PDF redline without altering existing pages.
5. **Independent Checker Gate (`src/checker/issues-list-check.ts`):** Fails closed. Independently reads the exported `.docx`/`.csv` AND the checked static redline `.docx` (zero Producer imports) to prove:
   - `issues-list-structure`: valid OOXML structure, zero tracked changes, zero hidden runs (`w:vanish`), no extra or nested `<w:tbl>`, cover strictly names `Original:` and `Modified:` before the table, valid 5-column `.docx` header / strict RFC-4180 7-column `.csv` header, empty response/notes columns, and zero un-neutralized CSV formula prefixes.
   - `issues-list-fidelity`: every word, number, currency symbol, percentage, and comparison operator in each row's original side exists in the redline's original token set, every token in each row's modified side exists in the modified token set (note: verified globally across the document's original/modified token sets; per-clause provenance matching is a future hardening step), every row represents a real change, missing tables are rejected unless a verified 0-item empty state is shown, and `.docx`/`.csv` row counts match when both are checked together.

---

## 2. Zero UI / CI Overlap

This PR makes **zero edits** to `app.html`, `src/app/styles/workspace.css`, `src/main.ts`, `src/app/flow.ts`, `src/common/*`, or `.github/workflows/*`.

---

## 3. Exact TypeScript API Contract for Claude's Export UI

### Imports

```ts
import {
  ISSUES_LIST_CSV_HEADERS,
  buildIssuesList,
  buildIssuesListDocx,
  buildIssuesListCsv,
  buildIssuesListCsvBytes,
  appendInsightsAppendixToPdf,
  type IssuesListFilter,
  type IssuesListTag,
  type IssuesListRow,
  type IssuesListSummary,
  type IssuesListOptions,
} from './producer/legal-intel';

import { runIssuesListExport } from './app/issues-list-flow';
// Existing checker client now exposes:
// checker.checkIssuesList(input)
```

### How to Export Issues List (Fail-Closed via Checker)

```ts
const summary = buildIssuesList(insightsDoc, report, {
  filter: selectedFilter, // 'all' | 'material' (`buildIssuesList` defaults to 'all'; UI may default to 'material' with a toggle to 'all')
  meta: {
    originalName: details.originalName,
    modifiedName: details.modifiedName,
    comparedAt: details.comparedAt,
    pairKind: released.pairKind,
  },
});

const reviewed = await runIssuesListExport(
  {
    staticRedlineDocx: released.staticRedline, // checked static redline bytes (Word↔Word, PDF↔PDF, or Word↔PDF)
    originalName: details.originalName,
    modifiedName: details.modifiedName,
    format: wantBoth ? 'both' : wantCsv ? 'csv' : 'docx',
    summary,
  },
  {
    buildDocx: (s) => buildIssuesListDocx(s),
    buildCsv: (s) => buildIssuesListCsvBytes(s),
    checkIssuesList: (input) => checker.checkIssuesList(input),
  },
);

if (reviewed.docx) save(reviewed.docx, DOCX_MIME, 'issues-list.docx');
if (reviewed.csv) save(reviewed.csv, 'text/csv;charset=utf-8', 'issues-list.csv');
// If withheld: show reviewed.report in the Checks panel (`output === 'issues-list'`).
```

### Optional PDF Summary Appendix (OFF by Default)

```ts
// Only when the user explicitly checks "Append summary after last page":
const pdfToSave = appendSummaryToggle.checked
  ? await appendInsightsAppendixToPdf(released.pdf, report, {
      originalName: details.originalName,
      modifiedName: details.modifiedName,
      comparedAt: details.comparedAt,
    })
  : released.pdf;
```

---

## 4. Recommended UI / UX Placement (Claude)

- **Export menu additions:**
  - `Issues List (.docx)` — *"Landscape review table with redlined changes and tags"*
  - `Issues List (.csv)` — *"Spreadsheet table for Excel or Google Sheets"*
  - Filter toggle right inside the Issues List export row / Insights tab header: **`All changes`** | **`Material changes only`** (show `summary.skippedMinorRows` count when filtered, e.g., *"3 minor punctuation edits hidden"*).
- **Optional PDF toggle (OFF by default):**
  - Subtle checkbox below PDF download: *"Append Legal Insights summary after the last page (for internal review)"*. Never enabled by default so opposing counsel never accidentally receives internal analysis.
- **Checks panel:**
  - Display `reviewed.report` under `issues-list` (`OUTPUT_NAME['issues-list']` = `"Issues List export"`). Two checks: `issues-list-structure` and `issues-list-fidelity`.

---

## 5. Handoff Status (per `AGENTS.md`)

- **Branch:** `pillar1/issues-list-export`
- **What works:**
  - Clause-level Issues List builder with tagging & `'all'`/`'material'` filter (`issues-list.ts`).
  - Landscape Word `.docx` exporter (`issues-list-docx.ts`), validated against Microsoft Open XML SDK schema.
  - RFC-4180 UTF-8 BOM `.csv` exporter with OWASP formula-injection neutralization (`issues-list-csv.ts`).
  - Optional PDF Legal Insights appendix appender (`pdf-appendix.ts`).
  - Independent fail-closed Checker gate (`src/checker/issues-list-check.ts`), wired through `report.ts`, `index.ts`, `protocol.ts`, `checker.worker.ts`, `checker-client.ts`, and `src/app/issues-list-flow.ts`.
  - Full TDD unit & sabotage tests + Open XML SDK schema validation + independent code review.
- **What's left:**
  - **Claude:** Add the Issues List `.docx`/`.csv` download buttons, `'all'`/`'material'` filter toggle, off-by-default PDF appendix checkbox, and Checks panel group in the reworked workspace UI, plus Playwright E2E coverage.
  - **Next PR:** **PR 3 of 3** — Checker-Verified Metadata & Hidden-Data Scrubber (`.docx`).
