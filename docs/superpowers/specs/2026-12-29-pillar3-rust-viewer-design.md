# Pillar 3 Design: Native Rust DOCX→HTML Viewer (`pillar3/rust-viewer`)

## Intent & Why
Replace `docxodus`'s `.NET` WASM `convertDocxToHtml` call with a native, MIT-licensed Rust DOCX→HTML renderer inside `crates/redline-docx-core`, while **keeping `docxodus`'s plain-JS `PaginationEngine`** for page layout in this PR. Loading the `.NET` runtime only on demand (when Rust comparison or viewing fails, or the Checker rejects Rust output) immediately eliminates the ~26 MB `.NET` WASM download on normal visits while keeping the `docxodus` fallback safety net intact for one more release cycle.

## Scope, Non-Goals & Anti-Goals
- **In scope (this PR, Option A):**
  1. Native Rust DOCX→HTML renderer (`crates/redline-docx-core/src/render_html/`) exported via `wasm-bindgen` as `render_docx_to_html(docx: &[u8]) -> Result<String, JsValue>`, wired into `'render-html'` in `src/producer/compare.worker.ts` (shared by `/app` and `/addin`).
  2. Lazy `.NET` `docxodus` loading in `src/producer/compare.worker.ts` (remove startup `engineReady()`).
  3. Independent runtime viewer check (`src/checker/viewer-check.ts`) comparing laid-out DOM pages against the static redline `.docx` (words, order, automatic clause numbers), with automatic fallback to `docxodus` rendering and a non-blocking one-line `.rl-notice` warning following `docs/design/3-styling-anything-new.md`.
- **Non-goals (deferred to the later `docxodus` removal PR):**
  - Do NOT write a new browser paginator in this PR; keep `docxodus`'s plain-JS `PaginationEngine`.
  - Keep `docxodus` in `package.json`, `src/producer/produce.ts`, and all 15 repair scripts intact.
  - Keep `accept-changes.ts` and `drop-unused-headers.ts` (used by other features).
  - Checker tests that currently use `docxodus` must be migrated to Rust in the removal PR, never deleted.
  - Fix `versions-01641` and unsupported block types (e.g. standalone equations) before removing the fallback.
- **Anti-goals:**
  - Weakening `buildRedline`'s sanitizer in `src/app/redline-view.ts`.
  - Changing any existing Checker rule or test.
  - Silently dropping words from unsupported OOXML features.
  - Redesigning the UI.
  - Putting any private contract files or screenshots into the public `redline` repo.

## Exact HTML & CSS Contract (`PaginationEngine` + `redline-view.ts`)
The Rust renderer outputs a standalone HTML5 document (`<!DOCTYPE html><html><head><style>…</style></head><body data-docx-compatibility-mode="…">…</body></html>`) consumed by `buildRedline(html)` and `PaginationEngine`:

- **Root & containers:**
  - `#pagination-staging.page-staging` (with `data-docx-compatibility-mode`)
  - `#pagination-container.page-container`
- **Sections (`[data-section-index]`):**
  - `data-page-width`, `data-page-height`, `data-content-width`, `data-content-height` (in `pt`, 1 decimal)
  - `data-margin-top`, `data-margin-right`, `data-margin-bottom`, `data-margin-left` (in `pt`)
  - `data-header-height`, `data-footer-height` (distances from paper edge in `pt`, per `page-geometry.js`)
  - Optional: `data-section-type` (`nextPage` | `continuous` | `oddPage` | `evenPage`), `data-page-num-start`, `data-page-num-fmt`, `data-cols`, `data-col-gap` (in `pt`)
  - Final trailing paragraph of a non-final section carries `data-section-mark="true"`
- **Header/footer registry (`#pagination-hf-registry`, `style="display:none"`):**
  - Entries with `data-section="<idx>"` and `data-hf-type="header-default|header-first|header-even|footer-default|footer-first|footer-even"`, honoring `w:titlePg`, `w:evenAndOddHeaders`, and cross-section inheritance.
- **Footnote registry (`#pagination-footnote-registry`, `style="display:none"`):**
  - Separator entries: `[data-footnote-separator="normal"]` and `[data-footnote-separator="continuation"]`
  - Footnote definitions: direct children `<div data-footnote-id="<id>" data-display-number="<n>" class="footnote-item">…</div>`
  - Body/table citations: `<a class="footnote-ref" data-footnote-id="<id>"><sup>…</sup></a>`
- **Endnotes:**
  - `<section class="endnotes"><hr /><ol><li data-endnote-number="<n>"><p>…</p></li></ol></section>` matching `PaginationEngine.measureSafeEndnoteBlocks`.
- **Automatic clause numbering:**
  - `<span data-list-marker="true" class="…"><span data-list-marker="true" class="…">1.</span><span data-list-marker="true"><span data-docx-tab="left" data-docx-tab-width="…"></span></span></span>`
  - Resolves `word/numbering.xml` (`abstractNum`, `num`, `lvlOverride`, `startOverride`, `lvlRestart`, `isLgl`, `pStyle`-inherited `numPr`, `numId="0"` suppression, `decimal`/`decimalZero`/`lowerLetter`/`upperLetter`/`lowerRoman`/`upperRoman`/`bullet`, `suff`, hanging indents).
  - Marker text formatting inherits from paragraph-mark `pPr/rPr` (and run style).
- **Redline classes & colour detection:**
  - Paragraph styles preserve `docx-<styleId>` class names — specifically `docx-RedlineCover*`, `docx-RedlineOldNumber`, and `docx-RedlineParagraphSign`.
  - Run styles emit **single-class CSS rules** (`span.docx-rNNNNNN { color: #…; text-decoration: …; background-color: #…; }`) so `buildRedline` reliably classifies `rl-ins`, `rl-del`, `rl-mvf`, `rl-mvt`, and `rl-fmt` for both standard (`#0000FF`/`#FF0000`) and alternative (`#AA00AA`/`#C55A11`) colours and counts change stops consistently with `docxodus`.
- **Tables:**
  - `<div align="…"><table><colgroup><col style="width: …pt;" /></colgroup>…</table></div>`
  - `gridSpan` → `colspan`, `vMerge` → `rowspan`, nested tables, `w:tblHeader` → `data-docx-header-row="true"`, `w:cantSplit` → `data-docx-cant-split="true"`, exact row height → `data-docx-row-height-rule="exact"` + `style="height: …pt;"`, table/cell borders, shading, cell margins, table-style inheritance, `w:sdt`/`w:customXml` row/cell unwrapping.
- **Fields, tabs, breaks, RTL, media & rich content:**
  - Page-number fields: `<span data-field="PAGE|NUMPAGES|SECTIONPAGES|STYLEREF" data-field-format="…">…</span>` and `<span data-legacy-page-number="true" data-field="PAGE">…</span>`.
  - Tabs: `<span data-docx-tab="left|center|right" data-docx-tab-width="…"></span>` (with optional `data-docx-tab-leader`).
  - Explicit page breaks: `<div class="page-break" data-page-break="true"></div>` (and paragraph `data-page-break-before="true"`, `data-keep-with-next="true"`, `data-keep-lines="true"`, `data-widow-control="false"`).
  - RTL: `dir="rtl"` from `w:bidi` / `w:rtl` / `w:bidiVisual`.
  - Pictures: embedded PNG/JPEG/GIF/WebP/BMP as `data:image/…;base64,…` with `wp:extent` or VML dimensions (WMF/EMF skipped safely without crashing).
  - Text boxes: `w:txbxContent` choosing `mc:Choice` vs `mc:Fallback` exactly once (never duplicating words), marked with `data-docx-textbox="true"`.
  - Content controls (`w:sdt`), hyperlinks (`<a>` without external `href` so words/styling stay intact), equations (`m:oMath`/`m:oMathPara` with `data-docx-math="true"` preserving all math text), line breaks (`<br />`).
- **Word-preservation & security:**
  - Unknown wrapper elements always recurse and preserve their text.
  - All document text, attributes, style IDs, font names, and alt text are strictly HTML/attribute-escaped (and unsafe CSS characters stripped). `buildRedline`'s sanitizer stays untouched and strict.

## On-Demand `docxodus` Loading & Independent Viewer Check
- `src/producer/compare.worker.ts` stops calling `engineReady()` at startup; `.NET` WASM loads only if Rust comparison fails/is refused, or if Rust viewer rendering fails/is rejected by `checkViewerPages`.
- `src/checker/viewer-check.ts` adds `CheckId = 'viewer-complete'` (`OutputKind = 'viewer'`). It imports ONLY from `src/checker/` and `src/common/namespaces` (`tests/unit/independence.test.ts` enforces this).
- `extractViewerSnapshot(root)` in `src/app/redline-view.ts` extracts ordered blocks from `.page-box` elements, ignoring `.rl-pagelabel`, `.rl-gap`, `[data-footnote-separator]`, `[data-docx-repeated-header-row="true"]`, `[data-field="PAGE|NUMPAGES|SECTIONPAGES"]`, `.footnote-ref`/`.endnote-ref`/`.footnote-number`, and separating `[data-list-marker]` (never treating `.docx-RedlineOldNumber` as an automatic marker).
- Fallback chain in `src/main.ts` and `src/addin/dialog.ts`:
  1. Rust HTML → `buildRedline` → `layOut` → `checkViewerPages`.
  2. On error or check failure: `docxodus` HTML → `buildRedline` → `layOut` → `checkViewerPages`.
  3. If fallback also fails: display the pages with a single-line plain `.rl-notice` warning (`--rl-panel`, sand `--rl-fmt` icon, dismiss button) stating that some words or clause numbers on screen may differ from the Word file while the downloaded Word files passed every check. Word downloads are never blocked.

## Test Plan
1. **Rust unit & Vitest HTML tests** (`crates/redline-docx-core/src/render_html/`, `tests/unit/rust-viewer-html.test.ts`) written failing-first covering every feature above, word preservation, and escaping.
2. **Independent viewer Checker tests** (`tests/unit/viewer-check.test.ts`) written failing-first covering clean docs, ignored page-number fields/repeats, and all 6 broken cases: missing paragraph, changed figure, wrong clause number, missing footnote, lost table cell, swapped paragraphs.
3. **Unit & E2E tests** (`compare-client.test.ts`, `compare.spec.ts`, `addin.spec.ts`, `large-document.spec.ts`, full Playwright suite): normal comparisons on `/app` and `/addin` make zero `/wasm/` requests; forced Rust failure loads `docxodus` and still produces a checked redline; viewer fallback and non-blocking warning work; side-by-side, room view, changed-pages switch, Legal Insights, dark page, and phone layout stay intact.
4. **72 reference pairs** (`redline-contracts/reference-pairs/`): fresh static redlines, Checker pass rate ≥ `71/72`, `checkViewerPages` on BOTH old and new viewers (reporting old viewer's false-alarm rate too), page counts within `max(1, ceil(2%))`, identical stop counts, plus 100-page render timing and normal-visit byte size.
5. **12-group screenshots** pushed only to `redline-contracts` branch `viewer-check` (cover, first changed page, table/footnote page; old vs new).
