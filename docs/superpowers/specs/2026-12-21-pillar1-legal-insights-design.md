# Pillar 1 — PR 1: Deterministic Legal Insights Engine (1A + 1B + 1C) & Claude UI Handoff

> **Status:** Engine implemented & tested on branch `pillar1/legal-insights-engine`. **Insights UI tab handed off to Claude** (which is reworking the workspace UI on a separate branch).
> **Owner's latest decisions (2026-12-21):**
> - Consolidate Pillar 1 from 5 PRs into **3 PRs**:
>   - **PR 1 (this PR):** Read-only Legal Insights engine (**1A Figures & Dates Digest** + **1B Defined-Term Ripple Checker** + **1C Broken Cross-Reference & Schedule Audit**) + Copy Digest formatter + unified Word/PDF adapters + Claude UI handoff spec.
>   - **PR 2 (next):** One-Click Issues List Export (`.docx` & `.csv`) + Checker verification.
>   - **PR 3 (later):** Checker-Verified Metadata & Hidden-Data Scrubber (`.docx`).
> - **Keep the redline completely uncluttered:**
>   - On screen: Legal Intelligence lives in its own **separate view / tab** (never crammed on top of the document canvas). Clicking any item jumps straight to that clause/page in the redline view.
>   - In downloaded redlines (Word & PDF): Keep the redline file itself **100% clean by default** (cover/legend on page 1 + contract, nothing extra that could accidentally be emailed to opposing counsel).
> - **Zero generative AI / LLM APIs**, **`$0` added server compute** (100% in-browser), **strict Producer/Checker independence**, MIT/Apache-compatible TypeScript code only.

---

## 1. Plain-English Goal

Before a midnight call, lawyers need instant answers to three questions across **Word↔Word**, **PDF↔PDF**, and **Word↔PDF** comparisons:

1. **Figures & Dates Digest (1A):** *"Did opposing counsel touch any dollar caps, baskets, percentages, basis points, interest rates, notice periods, deadlines, or financial ratios?"*
2. **Defined-Term Ripple Checker (1B):** *"If a defined term like `"Material Adverse Effect"` was tweaked, which other clauses in the contract now mean something different?"*
3. **Broken Cross-Reference & Schedule Audit (1C):** *"Did deleting or renumbering a section or schedule leave behind broken or silently shifted references (or broken Word `REF` fields)?"*

Every finding is **100% deterministic** and carries a `JumpTarget` so clicking any finding jumps the lawyer directly to the exact clause/page to verify with their own eyes in one second.

---

## 2. Why This Architecture Fits Without Duplicating Work

- **No double-diffing for Word↔Word:** Instead of re-running `docx-to-ir.ts` on both uploads, the engine consumes a single neutral intermediate model `LegalInsightsDoc` produced from whichever redline the Checker already passed:
  - **Word↔Word (in the browser with laid-out viewer):** `buildWordInsightsDoc(viewerRoot, { modifiedDocxBytes, meta })` reads exact `.page-box[data-page]` page numbers and exact `[data-chg]` stop IDs straight from the rendered shadow root (`contentOf(doc)`).
  - **Word↔Word (headless / tests / PR 2 exporters):** `fromStaticRedlineDocx(staticRedlineBytes, { meta, wordFieldRefs })` reads the checked static redline `.docx` directly.
  - **PDF↔PDF & Word↔PDF:** `buildPdfInsightsDoc(diff, { viewerRoot, modifiedDocxBytes, meta })` (or pure `fromPdfCompareOutput(diff, ...)`) converts `PdfCompareOutput` using the exact same sequential stop IDs as `src/app/pdf-flowing-view.ts`.
- **Clean branch isolation (`AGENTS.md`):** This PR creates **only** `src/producer/legal-intel/*`, `src/app/legal-insights-adapter.ts`, docs, and unit tests. It makes **zero edits** to `app.html`, `src/app/styles/workspace.css`, `src/main.ts`, `src/common/*`, or `.github/workflows/*`.
- **Producer/Checker independence:** Zero imports from `src/checker/` or `src/app/` inside `src/producer/legal-intel/`. Zero new npm packages. `tests/unit/independence.test.ts` stays green.

---

## 3. Exact TypeScript API Contract for Claude's UI

### Imports

```ts
import {
  analyzeLegalInsights,
  formatFiguresDigestPlainText,
  formatFiguresDigestMarkdown,
  formatFullInsightsPlainText,
  formatFullInsightsMarkdown,
  type LegalInsightsDoc,
  type LegalInsightsReport,
  type LegalInsightsCounts,
  type FigureChange,
  type FigureCategory,
  type FigureChangeKind,
  type DefinedTermRipple,
  type DefinedTermUsage,
  type DefinedTermStatus,
  type CrossRefIssue,
  type CrossRefSeverity,
  type CrossRefReasonKind,
  type JumpTarget,
} from './producer/legal-intel';

import {
  buildWordInsightsDoc,
  buildPdfInsightsDoc,
  findJumpElement,
} from './app/legal-insights-adapter';
```

### How to Run Analysis After a Comparison Passes Checks

Run this **lazily** (after the viewer finishes laying out the redline, or the first time the user opens the **Insights** tab) — a 400-clause contract analyzes in well under 500 ms.

```ts
// Word <-> Word (after layOut(doc, model) finishes)
const insightsDoc = await buildWordInsightsDoc(contentOf(doc), {
  modifiedDocxBytes: chosen.modified?.bytes, // enables Word REF/NOTEREF field-error audit
  meta: {
    originalName: details.originalName,
    modifiedName: details.modifiedName,
    comparedAt: details.comparedAt,
    pairKind: 'docx-docx',
  },
});
const report: LegalInsightsReport = analyzeLegalInsights(insightsDoc);

// PDF <-> PDF or Word <-> PDF (after renderFlowingRedlineView finishes)
const insightsDoc = await buildPdfInsightsDoc(rel.diff, {
  viewerRoot: contentOf(doc), // maps stopIds to exact flowing viewer page numbers
  modifiedDocxBytes: modified.kind === 'docx' ? modified.bytes : undefined,
  meta: {
    originalName: details.originalName,
    modifiedName: details.modifiedName,
    comparedAt: details.comparedAt,
    pairKind, // 'pdf-pdf' | 'docx-pdf' | 'pdf-docx'
  },
});
const report: LegalInsightsReport = analyzeLegalInsights(insightsDoc);
```

### `LegalInsightsReport` Shape

```ts
interface LegalInsightsReport {
  figures: FigureChange[];          // PR 1A
  definedTerms: DefinedTermRipple[]; // PR 1B
  crossRefs: CrossRefIssue[];       // PR 1C
  counts: {
    figures: number;
    definedTerms: number;
    definedTermUsages: number;
    crossRefs: number;
    crossRefErrors: number;         // broken + word_field_error
    crossRefWarnings: number;       // shifted / renumbered
    total: number;                  // figures + definedTerms + crossRefs
  };
  digest: {
    figuresPlainText: string;       // ready for navigator.clipboard.writeText(...)
    figuresMarkdown: string;
    fullPlainText: string;
    fullMarkdown: string;
  };
  meta?: {
    originalName?: string;
    modifiedName?: string;
    comparedAt?: string;
    pairKind?: 'docx-docx' | 'pdf-pdf' | 'docx-pdf' | 'pdf-docx';
  };
}
```

Each item carries:
- **`FigureChange`**: `{ id, clauseLabel, page, category, changeKind, before, after, contextSnippet, jump }`
  - `category`: `'currency' | 'percentage' | 'duration' | 'date' | 'threshold'`
  - `changeKind`: `'modified' | 'added' | 'removed'`
- **`DefinedTermRipple`**: `{ id, term, status, definitionClauseLabel, definitionPage, beforeSnippet, afterSnippet, diffSpans, usageCount, usages, definitionJump }`
  - `status`: `'modified' | 'added' | 'deleted'`
  - `usages[]`: `{ clauseLabel, page, snippet, occurrenceCount, jump }`
- **`CrossRefIssue`**: `{ id, referenceText, targetKey, severity, reasonKind, reason, clauseLabel, page, contextSnippet, jump }`
  - `severity`: `'error' | 'warning'`
  - `reasonKind`: `'broken' | 'shifted' | 'word_field_error'`

---

## 4. UI / UX Spec for Claude's Reworked Workspace

Follow the owner's 2026-12-21 design rules and Redline's existing visual language (dark workspace chrome, calm typography, crisp hairline borders, red `#FF5A5C` / blue `#5585FF` / green `#2CC285` / amber `#F5B841` semantic accents):

### Placement & Navigation
- Place **Insights** as a **separate tab / view** alongside the redline view (or top-level switcher: `Redline` | `Insights` with a subtle total badge from `report.counts.total`).
- Never overlay or squeeze Insights on top of the redline document canvas.
- Reset/clear cached `LegalInsightsReport` whenever `clearResults()` runs (new upload, remove file, or new redline).

### Sub-Tabs Inside Insights
1. **Figures & Dates** (badge: `report.counts.figures`)
   - Filter pills: `All` | `Currency` | `Percentages & bps` | `Deadlines & Time` | `Dates` | `Ratios`
   - Table / structured rows: **Clause & Page** | **Category** | **Before** (red/strikethrough if present, `—` if added) | **After** (blue/double-underline if present, `—` if removed) | **Context** (1-line snippet)
   - Primary button in header: **Copy Digest** (copies `report.digest.figuresPlainText` — optional menu/toggle for Markdown — and shows brief `"Digest copied"` toast feedback).
   - Empty state: *"No dollar amounts, percentages, deadlines, dates, or financial ratios were changed in this redline."*

2. **Defined Terms** (badge: `report.counts.definedTerms`)
   - Sorted by most ripple usages first (already sorted by engine).
   - Each card/row shows: **Term name**, status chip (`Modified` / `Added` / `Deleted`), definition clause & page, inline diff preview (`beforeSnippet` / `afterSnippet`; note `diffSpans` holds the full definition block's spans, not just the sentence), and expandable `"Used in N other clauses"` toggle (use **`usages.length`** for the number of clauses and `usageCount` for total occurrences; for `Deleted`, highlight clearly as *"Still referenced in N clauses"*).
   - Clicking the definition header jumps via `definitionJump`; clicking any usage row jumps via `usage.jump`.
   - Empty state: *"No defined terms had their definitions added, deleted, or modified."*

3. **Cross-References** (badge: `report.counts.crossRefs`)
   - Optional filter pills: `All` | `Errors` (`report.counts.crossRefErrors`) | `Renumbered / Shifted` (`report.counts.crossRefWarnings`)
   - Each row shows: severity dot/pill (`error` red for broken / Word field error, `warning` amber for shifted/renumbered), **Reference text** (e.g., `Section 7.3`), **Clause & Page**, **Plain-English reason** (e.g., *"Section 7.3 was deleted in this turn"* or *"Old Section 7.4 was renumbered to Section 7.3"*), and context snippet. Note: unmatched Word field errors (e.g., inside endnotes) carry `jump.blockIndex === -1`.
   - Empty state: *"No broken or shifted internal cross-references or schedule links were found."*

### Click-to-Jump Behavior
When the user clicks any row / usage / definition header:
1. Switch back to the **Redline** view (and if in PDF/Word↔PDF `original` mode, switch to `flowing` mode first so the shadow DOM is visible).
2. Ensure the target page is visible (if `pagesShown === 'changed'` and the target is an unchanged clause—common for Defined Term ripple usages and Cross-Ref warnings—switch to `'all'` pages automatically before scrolling).
3. Resolve the DOM element with `findJumpElement(contentOf(doc), target)` (skip if `target.blockIndex === -1 && target.stopId === undefined`).
4. Scroll it to roughly the upper third of the viewport (respecting `prefers-reduced-motion`).
   - If `target.stopId` is present: highlight with the existing `.rl-cur` ring and sync the change counter (`stopNow = target.stopId`).
   - If no `stopId` (unchanged clause): briefly pulse/highlight the returned block element (e.g. a subtle 1.5s highlight class) so the lawyer's eye lands immediately on the right paragraph.

### Privacy & Downloads
- Downloaded Word and PDF redlines stay **100% clean by default** (no Insights appended).
- PR 2 will add the standalone **Issues List** export (`.docx` & `.csv`) and optional *"Append summary after last page"* toggle consuming this exact `LegalInsightsReport`.
- All analysis runs 100% locally in the browser; no text leaves the device.

### Optional Follow-Up / Known Limitations
- In **PDF↔PDF** and **Word↔PDF** modes, changed blocks in `buildPdfInsightsDoc(..., { viewerRoot })` reflect exact **flowing redline viewer pages**; unchanged blocks (which have no `stopId`) fall back to their source PDF page numbers from `orig_boxes` / `mod_boxes`.
- Word `REF` / `NOTEREF` field-error detection applies whenever the modified upload is a `.docx` file (Word↔Word and Word↔PDF where modified is `.docx`).
- In **Word↔Word** viewer mode, `redline-view.ts` sets `fragmentParagraphs: true`, so a long definition paragraph split across a page boundary becomes two `IntelBlock`s (an edit only in the continuation fragment won't overlap the opening `"Term" means` scope).
- Very large contracts can optionally run `analyzeLegalInsights` in a worker if desired, though in-thread execution is ~45 ms for a 400-clause document.

---

## 5. Handoff Status (per `AGENTS.md`)

- **Branch:** `pillar1/legal-insights-engine` (PR 1 link recorded in the PR description and chat handoff).
- **What works:**
  - Complete pure-TS Legal Insights engine (`figures-digest.ts`, `defined-terms.ts`, `cross-refs.ts`, `docx-fields.ts`, `context.ts`, `adapters.ts`, `format-digest.ts`, `index.ts`).
  - Thin browser DOM adapter & click-to-jump helper (`src/app/legal-insights-adapter.ts`).
  - Full unit test coverage across English & French/Canadian formats, split diff tokens, anti-noise rules, real `docxodus` Word↔Word comparisons, PDF-compare IR, Word `REF`/`NOTEREF` fields, DOM adapter mocks, and a 400-clause performance test.
  - Strict Producer/Checker independence verified (`tests/unit/independence.test.ts`).
  - Zero edits to UI files (`app.html`, `workspace.css`, `src/main.ts`) or CI files.
- **What's left:**
  - **Claude:** Build the **Insights** tab UI in the reworked workspace consuming `buildWordInsightsDoc` / `buildPdfInsightsDoc`, `analyzeLegalInsights`, and `findJumpElement`, plus Playwright E2E tests covering click-to-jump and Copy Digest.
  - **Next feature PRs (after PR 1):** PR 2 (Issues List `.docx`/`.csv` export + Checker verification) and PR 3 (Checker-verified Metadata Scrubber `.docx`).
