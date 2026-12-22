# Pillar 1 — PR 3 of 3: Checker-Verified Metadata & Hidden-Data Scrubber (`.docx`)

> **Status:** Implemented & verified on branch `pillar1/metadata-scrubber`. **Export menu & standalone scrubber UI handed off to Claude** (which is reworking the workspace UI on a separate branch).
> **Base:** `origin/main` at commit `0b2ec86` (after **PR #61** and **PR #62** merged).
> **Owner's design rules:**
> - **Zero generative AI / LLM APIs**, **`$0` added server compute**, **100% in-browser**.
> - **Strict Producer/Checker independence:** Scrubbed `.docx` exports are **withheld** unless the independent Checker proves **both** zero visible text/formatting loss and zero leftover targeted metadata/hidden data.
> - **Zero UI / CI overlap:** No edits to `app.html`, `src/app/styles/workspace.css`, `src/main.ts`, `src/app/flow.ts`, `src/common/*`, `.github/workflows/*`, `package.json`, or `package-lock.json`.

---

## 1. Plain-English Summary

Before sending a clean Word draft to opposing counsel, lawyers need certainty that confidential metadata and revision history are gone without accidentally dropping a single word, digit, table, footnote, header, footer, or formatting attribute.

PR 3 adds a 100%-local **Scrub & Export Clean** pipeline:

1. **Producer Scrubber (`src/producer/scrub-docx.ts`):**
   - Accepts all tracked changes (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`, `*Change` records, `word/settings.xml` `<w:trackRevisions/>`).
   - Removes all comment parts (`comments.xml`, `commentsExtended.xml`, `commentsIds.xml`, `commentsExtensible.xml`, `people.xml`), their `.rels`, `[Content_Types].xml` overrides, and comment anchor/reference tags (`commentRangeStart`, `commentRangeEnd`, `commentReference`), pruning only anchor runs that become empty.
   - Clears identifying properties in `docProps/core.xml` (`creator`, `lastModifiedBy`, `title`, `subject`, `description`, `keywords`, `category`, `contentStatus`, `lastPrinted`, `revision`, `created`, `modified`) and `docProps/app.xml` (`Company`, `Manager`, `Template`, `TotalTime`, `Application`, `AppVersion`, `HyperlinkBase`, `DocSecurity`, `HeadingPairs`, `TitlesOfParts`, `HLinks`, `LinksUpToDate`, `SharedDoc`), and deletes `docProps/custom.xml` and `docProps/thumbnail.*` (along with `.rels` and `[Content_Types].xml` overrides).
   - Strips all `w:rsid*` editing-session attributes across `word/**/*.xml`, `<w:rsid>` in `styles.xml`, and `<w:rsids>` in `settings.xml`.
   - Removes unbound `customXml/item*.xml` / `itemProps*.xml` stores and their `.rels` while **preserving** any `customXml/` store referenced by `<w:dataBinding w:storeItemID="..."/>`.
   - Detects `w:vanish` hidden text runs (direct and style-inherited, respecting `<w:vanish w:val="0"/>` / `"FALSE"` overrides and ignoring paragraph-mark `<w:pPr><w:rPr><w:vanish/>`). By default (`removeHiddenText: false`), reports how many hidden runs were found without removing them. When opted in (`removeHiddenText: true`), removes hidden text runs while preserving field/footnote markers and all visible text. *(Note: `w:webHidden` and `w:specVanish` are out of scope for PR 3.)*
   - Produces a structured `ScrubDocxReport` with a plain-English `summary`.

2. **Independent Checker Gate (`src/checker/scrub-check.ts`):**
   - Zero imports from `src/producer/` or `src/app/`, zero `jszip`/`pdf-lib`/`docxodus`.
   - `scrub-content-intact`: independently re-reads the original upload (`'accepted'` view) and the scrubbed `.docx`, proving every visible character, formatting bit, clause number, hyperlink, ink mark, shape type, and part matches 100% (stripping `FORMAT.hidden` chars and hidden-only links from the expected reading only when `removeHiddenText: true`).
   - `scrub-metadata-clean`: independently verifies zero tracked changes / `<w:trackRevisions/>`, zero comment or people parts/rels/anchors, zero identifying `core.xml`/`app.xml` fields, no `docProps/custom.xml` or thumbnail, zero `w:rsid*` attributes or `<w:rsid>`/`<w:rsids>` elements, zero unbound `customXml/` parts, and (when `removeHiddenText: true`) zero remaining hidden text.
   - `scrub-structure`: verifies `structureProblems(scrubPkg)` is empty.

3. **Fail-Closed Orchestration (`src/app/scrub-flow.ts`):**
   - Releases scrubbed `.docx` bytes **only** when `checkReport.output === 'scrubbed-docx'`, `checkReport.passed === true`, `checkReport.checks.length === 3`, and all 3 required checks pass.

---

## 2. Exact TypeScript API Contract for Claude's UI

### Imports

```ts
import {
  scrubDocx,
  type ScrubDocxOptions,
  type ScrubDocxReport,
  type ScrubDocxResult,
} from './producer/scrub-docx';
// Or off-main-thread via CompareClient:
// const { docx, report } = await compare.scrubDocx(docxBytes, { removeHiddenText });

import {
  runScrubDocx,
  type RunScrubDocxInput,
  type RunScrubDocxDeps,
  type RunScrubDocxResult,
} from './app/scrub-flow';
// Existing CheckerClient now exposes:
// checker.checkScrubbedDocx(input)
```

### Types

```ts
export interface ScrubDocxOptions {
  /** Remove hidden text runs (w:vanish). Defaults to false (report only). */
  removeHiddenText?: boolean;
}

export interface ScrubDocxReport {
  trackedChangesRemoved: number;
  trackRevisionsDisabled: boolean;
  commentsRemoved: number;
  commentPartsRemoved: number;
  propertiesCleared: number;
  customPropertiesRemoved: boolean;
  thumbnailRemoved: boolean;
  rsidsRemoved: number;
  customXmlStoresRemoved: number;
  customXmlStoresPreserved: number;
  hiddenTextRunsFound: number;
  hiddenTextRunsRemoved: number;
  /** Plain-English summary suitable for showing directly to the user. */
  summary: string;
}

export interface ScrubDocxResult {
  docx: Uint8Array;
  report: ScrubDocxReport;
}
```

### How to Scrub & Verify (Fail-Closed via Checker)

```ts
const result = await runScrubDocx(
  {
    originalDocx: modifiedBytes, // or any standalone uploaded .docx
    removeHiddenText: removeHiddenCheckbox.checked, // OFF (false) by default
  },
  {
    scrubDocx: (bytes, opts) => compare.scrubDocx(bytes, opts),
    checkScrubbedDocx: (input) => checker.checkScrubbedDocx(input),
  },
);

if (result.docx) {
  save(result.docx, DOCX_MIME, 'clean-scrubbed.docx');
  showScrubSummary(result.scrubReport.summary);
} else {
  // Withheld! Show result.checkReport under OUTPUT_NAME['scrubbed-docx'].
  showChecks(result.checkReport);
}
```

---

## 3. Recommended UI Placement (Claude)

- **Export menu item:** `Download Clean (Metadata Scrubbed)` — *"Accepts tracked changes and strips comments, author/company properties, and editing-session IDs"*
- **Standalone quick action:** Allow scrubbing any single uploaded `.docx` without running a comparison.
- **Hidden-text option (OFF by default):** Checkbox *"Also remove hidden text (`w:vanish`)"*. When `false` and `scrubReport.hiddenTextRunsFound > 0`, show a non-alarming notice telling the user how many hidden-text runs were found and preserved.
- **Checks panel:** Display `result.checkReport` under `OUTPUT_NAME['scrubbed-docx']` (`"Scrubbed Word file (metadata removed)"`) with its 3 checks: `scrub-content-intact`, `scrub-metadata-clean`, and `scrub-structure`.

---

## 4. Handoff Status (per `AGENTS.md`)

- **Branch:** `pillar1/metadata-scrubber`
- **What works:** Producer scrubber, Producer worker/client (`compare.scrubDocx`), independent Checker gate, Checker worker/client (`checker.checkScrubbedDocx`), fail-closed `runScrubDocx`, and Open XML SDK schema validation.
- **What's left (UI):** Wire Export menu item, optional standalone scrubber trigger, off-by-default `removeHiddenText` checkbox, and Scrub Report / Checks panel display.
