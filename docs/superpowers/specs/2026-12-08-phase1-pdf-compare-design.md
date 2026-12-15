# Phase 1 Design Spec: Client-Side PDF-to-PDF & Word-to-PDF Comparison

- **Date:** 2026-12-08
- **Status:** Ready for Owner Approval (Builder Check Complete)
- **Base Commit:** `main` at `a9ded9d` (includes PR #48, PR #49, PR #50, and PR #51)
- **Stage 2A Proof:** Benchmarked on `spike/phase1-pdf-compare` (`spike/BENCHMARK_REPORT.md` & `spike/pdf-inspector-cid-space-fix.patch`)

---

## 1. Intent & Why

Redline today delivers mathematically verified **Word-to-Word (`.docx` ↔ `.docx`)** legal comparisons directly inside the browser. However, corporate and commercial lawyers regularly receive counterparty markups or execution drafts as **PDFs** and need two capabilities without buying enterprise desktop licenses or leaking privileged contracts to third-party servers:

1. **PDF-to-PDF (`original.pdf` ↔ `modified.pdf`):** Including born-digital contracts where edits shift paragraphs across dozens of pages (eliminating the fake page-shift churn seen in naive page-by-page PDF tools), contracts with ruled/borderless tables and footnotes, scanned contracts, mixed PDFs (digital body + scanned wet-ink signature pages), and PDFs carrying stale Mode-3 (`3 Tr`) invisible OCR layers.
2. **Word-to-PDF (`original.docx` ↔ `modified.pdf` or `original.pdf` ↔ `modified.docx`):** Comparing a lawyer's clean Word draft directly against a counterparty's PDF or signed execution copy.

Everything in Phase 1 runs **100% locally in the visitor's browser** at **$0 marginal server compute** and **zero server uploads** (even for PDF exports), leaving existing Word-to-Word comparisons completely untouched.

---

## 2. Goals, Non-Goals & Anti-Goals

### Goals
- **Unified Auto-Routing Uploads:** Accept both `.docx` and `.pdf` in both upload slots (`original` and `modified`) and automatically dispatch:
  - `.docx` + `.docx` → Existing Word-to-Word pipeline (unchanged).
  - `.pdf` + `.pdf` → Browser-native PDF↔PDF pipeline.
  - `.docx` + `.pdf` (either order) → Browser-native Word↔PDF pipeline.
- **Reflow-Resilient Flowing Redline:** Reconstruct logical paragraphs, headings, tables, and a separated footnote stream from PDFs before running word-level Myers diffs + clause move detection, incorporating Stage 2A's three proven fixes (CID `/ToUnicode` space-width fix, bottom-of-page footnote stream separation, and borderless 2-column definitions table row-alignment) plus Redline's existing Producer DOCX reader for resolved numbering/caps/footnotes.
- **Lazy, Zero-Cost Offline OCR (`PP-OCRv6 Small`):** Run Apache-2.0 `PP-OCRv6 Small` (`31.11 MB` across det/rec/dict) via `onnxruntime-web` strictly on pages requiring OCR (`pages_needing_ocr`: scanned, image-only, or Mode-3 `3 Tr` stale invisible-OCR pages), with permanent Cache API storage, clear plain-English notice, two-stage download + page-scan progress bar, dynamic countdown estimate, and clean Cancel support.
- **Dual Interactive Viewer:** Open every PDF↔PDF and Word↔PDF comparison on **Flowing Legal Redline** by default, with a one-click **[Flowing Redline | Original Pages]** toggle, an automatic plain-English nudge banner pointing to **Original Pages** whenever OCR ran or non-text visual edits exist, exact original PDF page highlights (blue/red), and a toggleable **Visual Pixel Diff** overlay (PDF↔PDF) for wet-ink signatures, stamps, redactions, charts, and images.
- **100%-Local Download Suite:** Generate and release **Flowing Redline PDF**, **Flowing Redline · Changed Pages PDF**, **Annotated Original PDF**, **Word · Static Redline (`.docx`)**, and **Check Report (`.txt`)** strictly inside the browser with zero OnlyOffice server upload.
- **Independent Checker & Honest Verification Badge:** Enforce strict `src/checker/` independence (`tests/unit/independence.test.ts`), reading raw `.pdf`/`.docx` inputs independently with `pdfjs-dist` and `saxes`, surfacing **"Verified Character & Visual Coverage (Layout Reconstructed)"** and gating every download on passing checks.
- **Reusable Core:** Keep the Rust WASM comparison engine completely free of DOM/browser APIs so future desktop (Tauri) and Word/Outlook Add-In builds can compile and call the same crate directly.

### Non-Goals
- **No tracked-changes (`.docx` `<w:ins>`/`<w:del>`) export** for PDF↔PDF or Word↔PDF outputs (Phase 1 exports **Word · Static Redline (`.docx`)** + three PDFs + **Check Report**; tracked-changes `.docx` stays exclusive to Word↔Word).
- **No changes to existing Word↔Word behavior:** `docxodus` comparison, static/tracked Word outputs, OnlyOffice PDF conversion, or Word↔Word UI/checks remain completely untouched.
- **No encrypted / password-protected PDF support:** Password-protected PDFs are refused on upload with a clear plain-English message asking the user to save an unlocked PDF copy first.
- **No legacy `.doc`, `.rtf`, `.odt`, or handwriting transcription:** Non-handwritten printed text goes through `PP-OCRv6 Small`; cursive wet-ink signatures are surfaced visually by **Visual Pixel Diff**, not transcribed into synthetic words.
- **No user accounts, server-side document storage, hosted OCR APIs, or generative LLMs.**

### Anti-Goals (Must Never Happen)
- Downloading **any** (>0 bytes) OCR WASM or ONNX files during Word↔Word or purely born-digital PDF comparisons.
- Uploading user PDFs, DOCX-vs-PDF intermediates, or Phase 1 PDF outputs to the OnlyOffice container or any external server.
- Trusting or hiding differences behind stale Mode-3 (`3 Tr`) invisible OCR layers when visible raster content contradicts them.
- Claiming *"Mathematically Verified"* on layout-reconstructed PDF comparisons.
- Shipping any static file larger than Cloudflare Workers' **25 MiB** (`26,214,400` bytes) asset limit in `dist/`.
- Introducing any new AGPL dependency or breaking `src/checker/` ↔ `src/producer/` isolation.

---

## 3. Hard Constraints & Measured Asset Budgets

| Constraint | Exact Requirement | Verified Evidence / Limit |
| :--- | :--- | :--- |
| **CSP Privacy Lock (`app.html`)** | `connect-src 'self'` (plus `ws://localhost:*` stripped in Vite prod build); zero external CDN/API fetches. | `app.html:9`, `vite.config.ts:49-59` |
| **Cloudflare Static Asset Limit** | Every individual file under `dist/` MUST be `< 25 MiB` (`26,214,400` B). | Cloudflare Workers Static Assets limit |
| **Rust PDF Core WASM Size** | `pdf_compare_wasm_bg.wasm`: `6,422,048` B raw (`6.12 MiB`), `1,696,756` B Brotli-11 (`~1.62 MiB`). | Stage 2A spike build (`spike/BENCHMARK_REPORT.md §2.1`) |
| **ONNX Runtime Web WASM Size** | Bundle ONLY `ort-wasm-simd-threaded.wasm` (`14,848,852` B = `14.16 MiB`) + glue `.mjs`. **Forbid** `ort-wasm-simd-threaded.jsep.wasm` (`29 MB`) and `ort-wasm-simd-threaded.asyncify.wasm` (`28 MB`). | Verified in `node_modules/onnxruntime-web/dist/` (`ls -lh`) |
| **`PP-OCRv6 Small` Model Sizes** | `pp-ocrv6_small_det.onnx` (`9,880,512` B = `9.42 MiB`), `pp-ocrv6_small_rec.onnx` (`21,159,378` B = `20.18 MiB`), `ppocrv6_dict.txt` (`74,947` B = `73.19 KiB`); total **`31,114,837` B (`~29.67 MiB`)**. | Verified Apache-2.0 (`GreatV/oar-ocr` `v0.7.0`) |
| **Cross-Origin Isolation** | Run `ort.env.wasm.numThreads = 1` with SIMD enabled so no `COOP`/`COEP` headers are required across Chrome, Safari, Edge, and Firefox. | Standard Web Worker + SIMD; avoids breaking same-site blob/iframe behavior |
| **Licensing** | New crates, JS packages, and ONNX weights MUST be **MIT / Apache-2.0 / MPL-2.0 / BSD** (zero new AGPL). Repo remains AGPL-3.0 overall due to existing PDF container. | `handoff_phase1_and_cleanup.md §0.4` |
| **Upload Cap** | Keep existing `MAX_FILE_BYTES = 25 * 1024 * 1024` (`25 MB`) per upload slot. | `src/app/validate-meta.ts:5` |

---

## 4. Approaches Considered & Owner Decision

| Approach | Summary | Why Chosen or Rejected |
| :--- | :--- | :--- |
| **1. Browser-Native Dual-View Engine *(Owner Selected)*** | Parse PDF layout & words via Rust WASM (`pdf-inspector` + patches + `lopdf`) and OOXML via Producer reader; run Myers diff + move detection in Rust WASM; lazily OCR `pages_needing_ocr` in a Web Worker using `PP-OCRv6 Small`; show **Flowing Redline** + **Original Pages (Highlights + Visual Pixel Diff)**; build all PDF/DOCX exports 100% locally in browser (`pdf-lib`, `jszip`). | Meets every privacy, $0-server-compute, reflow-resilience, scanned-signature, and offline-download requirement without bloating server containers. |
| **2. Synthetic `.docx` → `docxodus` + OnlyOffice** | Convert PDF into a fake `.docx` and pass to existing Word engine + server PDF container. | Breaks 100%-local PDF downloads (sends PDF-originated contracts to OnlyOffice), discards X/Y boxes needed for original-page highlights, loads 9 MB `.NET` WASM unnecessarily, and mangles tables/scans. |
| **3. Original-Page Highlights Only** | Draw red/blue diff highlights directly on original PDF pages without Flowing Redline. | Fails core legal UX: a 1-paragraph edit on page 2 shifts lines across 50+ pages and floods every downstream page with false noise. |

---

## 5. Product & UX Design (Owner-Confirmed)

### 5.1 Upload Slots, Routing & Plain-English Validation
- **Accepted inputs:** Update `app.html` (`accept=".docx,.pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document,application/pdf"`) and helper copy from `.docx only` to `.docx or .pdf, up to 25 MB each`.
- **Upload inspection & routing (`src/app/validate-meta.ts` + `src/app/upload-inspect.ts`):**
  - Reject `.doc` with existing Word save-as `.docx` guidance; reject anything else with `"Only .docx and .pdf files can be compared."`
  - Empty / oversized (`> 25 MB`) files keep existing messages.
  - For `.pdf` uploads:
    1. Check `%PDF-` header bytes (allowing up to 1,024 leading junk bytes per PDF spec). Invalid files show: `"The original [or modified document] could not be read as a PDF file."`
    2. Inspect header/object encryption & structural readability via lightweight header/PDF.js validation in `inspectUpload`:
       - Password-protected / encrypted PDFs (`/Encrypt` dictionary when PDF.js raises `PasswordException`): refuse immediately with `"The original [or modified document] is password-protected. Please save an unlocked PDF copy and upload that."`
       - Zero-page / unreadable PDFs: refuse cleanly with `"The original [or modified document] has no readable pages."`
    3. File card displays `<basename>`, `<role> · pdf · <N> pages · <size>` (or `<role> · docx · <size>`).
  - Tracked-changes notice (`TRACKED_NOTICE`) remains active whenever a uploaded `.docx` contains existing Word tracked changes in Word↔Word or Word↔PDF mode.
  - Pair mode resolution: `pairKind = 'docx-docx' | 'pdf-pdf' | 'word-pdf'` (`word-pdf` handles both `original=.docx, modified=.pdf` and `original=.pdf, modified=.docx`, preserving directionality in the redline!).

### 5.2 Lazy OCR Notice, Two-Stage Progress Bar & Countdown
Triggered **only** when the pre-compare Rust WASM structure probe (`analyze_pdf`) reports `pages_needing_ocr.length > 0` across either PDF (zero OCR UI, countdown, or network activity for purely born-digital comparisons):

1. **Clear Plain-English Notice (`#loading` panel):**
   - Headline: **`reading scanned pages on your device`**
   - Explanation:
     - Standard scanned/hybrid case: *"`<K>` of `<T>` pages are scanned images (`pages <list>`), so reading them cleanly takes a little extra time. Only those pages are scanned, and everything stays private in your browser."*
     - When any flagged page has `invisible_text_layer` (`3 Tr`): append *"(Pages `<list>` contain a hidden background text layer; scanning the printed image directly ensures nothing stale is trusted.)"*
     - When `K > 20`: add a calm advisory line: *"This large scan (`<K>` pages) may take `<min>–<max>` minutes on this device; you can cancel anytime without losing your files."*
2. **Two-Stage Deterministic Progress Bar & Live Time Estimate:**
   - **Stage A (Download, omitted completely when Cache API hit):** Shows `"Downloading offline OCR files once (<loaded MB> / 29.7 MB) — saved in your browser for future visits"` with an ARIA `role="progressbar"` (`0% → 100%`). If `caches.match(...)` already holds all 3 verified Small files (`redline-ocr-models-v1`), Stage A is skipped completely (**0 network bytes**).
   - **Stage B (Page-by-Page Scan):** Progress bar tracks completed OCR pages (`Scanning page <done> of <total>` across both documents combined).
   - **Dynamic Countdown (`pdf-countdown`):** Starts at **`Math.round(remainingPages * 12)` seconds** (`~12s/page` CPU baseline calibrated from Stage 2A `PP-OCRv6 Small` benchmarks of `9.6s–15.7s/page`). After each finished OCR page, updates `avgSecPerPage = elapsedOcrMs / 1000 / donePages` (simple running average) so remaining seconds adapt to the user's actual device CPU (`about N seconds left` → `almost done` if an individual page runs past remaining estimate).
3. **Cancel Control:**
   - A clean **`Cancel`** button inside the loading screen terminates the active OCR worker and cancels the comparison cleanly, returning to `idle` with both chosen files preserved in their slots so the user isn't forced to re-upload.

### 5.3 Dual Interactive Viewer (`Flowing Redline` First + `Original Pages`)
- **Word↔Word (`docx-docx`):** Viewer toolbar (`#viewer-tools`) stays identical to today (no view-mode switcher, no Visual Diff toggle).
- **PDF↔PDF & Word↔PDF:**
  - **Always opens in `Flowing Redline`** (owner confirmed).
  - **Toolbar Additions in `#viewer-tools`:**
    - Segmented mode toggle: **`[ Flowing Redline | Original Pages ]`** (`aria-pressed`).
    - When in **Original Pages** (PDF↔PDF only): segmented toggle **`[ Visual diff: Off | On ]`** (`aria-pressed`) showing visual-only count badge when `> 0`. Defaults to **`On`** when `visualCount > 0` and **`Off`** when `visualCount === 0` (always user-toggleable on PDF↔PDF; hidden on Word↔PDF).
    - `[All pages | Changed pages]`, `[Dark | Light page]` (applies to Flowing Redline sheet; Original Pages always stays crisp dark-desk + white PDF page sheets), and `[N / Total ↑ ↓]` change navigator:
      - In **`Flowing Redline`** view: `[All pages | Changed pages]` and `[N / Total ↑ ↓]` cover text changes (`inserted + deleted + moved`). If `textChanges === 0 && visualCount > 0`, `Flowing Redline` displays `0 / 0` with the automatic banner nudging straight to **Original Pages**.
      - In **`Original Pages`** view: when `[Visual diff: On]` (the default whenever `visualCount > 0`), `[All pages | Changed pages]` keeps every PDF page holding **either** a text highlight **or** a visual-diff box, and `[N / Total ↑ ↓]` steps chronologically across both text highlights and visual-diff stops in page order (so a 50-page contract with 0 text edits and 1 wet-ink signature on page 25 jumps straight to page 25). When `[Visual diff: Off]`, page filtering and `[N / Total ↑ ↓]` reflect text highlights only.
  - **Automatic Nudge Banner (`#ocr-visual-banner`, dismissible):**
    - Shown at top of **Flowing Redline** whenever **(a)** any page required OCR OR **(b)** Visual Pixel Diff detected ≥ 1 non-text visual change region.
    - Copy (tailored cleanly):
      - `textChanges === 0 && visualCount > 0`: *"No text wording changed, but `<V>` non-text visual difference(s) (such as signatures, stamps, or graphics) were found on the pages."* + button **`View Original Pages`**.
      - OCR + Visual changes (`textChanges > 0`): *"This comparison included scanned pages and `<V>` non-text visual difference(s) (such as signatures, stamps, or graphics). Check **Original Pages** to inspect them directly on the document."* + button **`View Original Pages`**.
      - OCR only: *"`<K>` scanned page(s) were read with offline OCR. Review **Original Pages** beside the redline to verify signatures or tightly packed figures directly on the scan."* + button **`View Original Pages`**.
      - Visual changes only (`textChanges > 0`): *"`<V>` non-text visual change(s) (signatures, stamps, images, or redactions) were found on the pages."* + button **`View Original Pages`**.
  - **Flowing Redline Behavior:**
    - Renders the browser-built flowing static redline inside a styled document sheet container matching Redline's existing typography (`Liberation Serif` / `Gelasio` body font from `/fonts/standins/`, Litera styles: inserted blue `0000FF` double-underlined, deleted red `FF0000` strikethrough, moved green `008000` double-strikethrough / double-underlined).
    - First page is the clean **Comparison Cover Page** (`Original`, `Modified`, `Compared at`, `Verification tier`, legend, and counts).
    - Footnotes separated into a clean **Footnotes** section at the end of the flow so page-break reflow never causes fake cross-footnote churn.
    - Clicking any change stop in Flowing Redline provides a subtle contextual jump action (`Inspect on Original Page`) or switching views preserves the closest active change stop (`stopNow`).
    - Keyboard `↑`/`↓` navigation (`#prev-change` / `#next-change`) skips cleanly across pages and automatically scrolls/filters with `[All pages | Changed pages]`.
  - **Original Pages Behavior:**
    - Rendered incrementally via `pdfjs-dist` `<canvas>` with lazy viewport rendering (IntersectionObserver + LRU cache of max 12 rendered page canvases so 100+ page contracts never exhaust browser GPU/RAM).
    - **PDF↔PDF Layout:** Aligned two-column spread (**Original page** on left with translucent red `#FF5A5C` word bounding-box highlights + **Modified page** on right with translucent blue `#5585FF` word bounding-box highlights; stacks vertically `< 960px` viewport). Page alignment pairs inserted/deleted pages gracefully (showing a calm `"Page inserted here — not in original"` or `"Page removed from modified"` placeholder tile opposite unmatched pages instead of desynchronizing every subsequent page).
    - **Word↔PDF Layout:** Displays the uploaded PDF pages (left/main canvas) with word highlights, plus an anchored marginal/side **Word Version Difference Strip** next to each page listing deletions or insertions from the `.docx` side that have no PDF coordinate on that page (clicking a change stop navigates smoothly between highlighted boxes and Word-side cards).
    - **Visual Pixel Diff Overlay (PDF↔PDF toggle `On`):**
      - Computed upfront during `create` via **fingerprint-gated streaming** (§6.5) on matched page pairs that differ in non-text graphics or ran OCR, and cached cleanly as lightweight `VisualDiffBox[]` coordinates (typically `0 ms` on untouched born-digital text pages).
      - Runs deterministically at `150 DPI` (`scale ≈ 2.083`), aligning subtle sub-pixel translations, masking out bounding boxes of all recognized/extracted text tokens (plus small dilation padding) so ordinary text reflow never lights up as a pixel difference, and drawing crisp translucent amber boxes (`#D97706`) directly over non-text changes (wet-ink signatures, stamps, redactions, charts, altered logos/tables).

### 5.4 Sidebar Summary, Verification Panel & 100%-Local Exports
- **Summary Cards (`#section-changes`):**
  - `inserted`, `deleted`, `moved`, plus `visual` (shown on PDF↔PDF whenever the visual scan runs—showing `0` or the count of non-text regions found; hidden on Word↔Word and Word↔PDF). Total count (`#changes-total`) reflects text change counts (`inserted + deleted + moved`).
- **Verification Panel (`#section-checks`):**
  - Displays **"Verified Character & Visual Coverage (Layout Reconstructed)"** badge in the group header (`#heading-pdfcompare`), clearly distinct from Word↔Word's mathematical proof.
  - Lists plain-English pass/fail results for each automated check (§6.6) populated immediately upon `create` completion for eager exports (and updated in-place when lazy exports run on click), including downloadable **`redline-check-report.txt`**.
- **Export Menu (`#download` split button + `#download-menu`, all 100% browser-local for PDF comparison):**
  - **Built & Checker-verified eagerly during `create`:** **`Word Static Redline (.docx)`** and **`Flowing Redline PDF`** (fast in-browser construction; guarantees full file-only Checker independence before the viewer opens and ensures `#section-checks` + cover counts are verified upfront).
  - **Built & Checker-verified lazily on first download click:** **`Flowing Redline · Changed Pages PDF`** and **`Annotated Original PDF`** (matching Redline's existing on-demand changed-pages UX so 100-page target PDFs are only cloned and annotated when requested).
  1. **`pdf · flowing redline`** *(default selected on PDF↔PDF / Word↔PDF)* — `"Continuous legal redline, reflow-free · built in browser"`. Built locally with `pdf-lib`: Cover page + flowing headings, paragraphs, tables, and separated footnotes with Litera red/blue/green styling, page numbers, and margins. Released only when Flowing Redline PDF passes Checker checks.
  2. **`pdf · flowing · changed pages`** — `"Cover page + pages with changes · built in browser"`. Cut locally from the Flowing Redline PDF via existing `pdf-lib` page-cutting + independent Checker verification (withheld if checks fail; cleanly disabled with `"Not offered: no text wording changed (use Annotated Original PDF for visual differences)"` when `textChanges === 0`).
  3. **`pdf · annotated original`** — `"Original PDF pages with highlights + cover page"`. Prepends a crisp Summary Cover Page onto the uploaded Modified PDF (for PDF↔PDF, or the uploaded PDF for Word↔PDF) via `pdf-lib`, draws translucent blue highlight boxes / red callout highlights and margin annotations per page, and stamps amber visual-change markers if any Visual Diff regions were found (remains enabled even when `textChanges === 0 && visualCount > 0`). Released only if annotated PDF passes Checker check.
  4. **`word · static redline`** — `"Marked up, no tracked changes · built in browser"`. Generates a valid `.docx` package via `jszip` directly from the Flowing Redline IR (cover page, legend, body paragraphs, tables, separated footnotes, matching `static-redline.ts` Litera styles) validated by Checker OOXML structure + completeness checks.
  - **Updated Privacy Copy:** `#pdf-note` and footer dynamically read cleanly for PDF inputs: *"Everything for this PDF comparison—reading, OCR, redlining, and every download—runs strictly in your browser. Nothing is uploaded to any server."* (Word↔Word keeps its exact existing notice for OnlyOffice PDF conversion.)

---

## 6. Architecture & Module Design

### 6.1 Module Ownership & Strict Independence Boundaries

```text
                       ┌─────────────────────────────┐
                       │   src/app/  (Orchestrator)  │
                       │ flow.ts, pdf-raster.ts, UI  │
                       └───────┬─────────────┬───────┘
             calls & awaits    │             │    hands uploads + outputs
             (Producer output) ▼             ▼    (independent re-read)
   ┌─────────────────────────────────┐ ┌──────────────────────────────────┐
   │ src/producer/                   │ │ src/checker/                     │
   │ - compare.worker.ts (Word↔Word) │ │ - pdf.ts (existing PDF.js core)  │
   │ - pdf-compare.worker.ts (NEW)   │ │ - pdf-compare-check.ts (NEW)     │
   │ - pdf-ocr.worker.ts (NEW)       │ │ - checker.worker.ts (extended)   │
   │ - docx-to-ir.ts (NEW)           │ │ - report.ts (extended CheckIds)  │
   │ - local-exporters.ts (NEW)      │ └──────────────────┬───────────────┘
   │ - static-redline.ts / etc.      │                    │ only imports
   └──────────────┬──────────────────┘                    ▼
                  │ wasm / workers          ┌──────────────────────────────┐
                  ▼                         │ src/common/ (<80 non-blank)  │
   ┌─────────────────────────────────┐      │ + 'saxes' + 'pdfjs-dist'     │
   │ crates/redline-pdf-core/        │      └──────────────────────────────┘
   │ (DOM-free Rust → WASM crate)    │
   └─────────────────────────────────┘
```

**Critical Independence Rule (`tests/unit/independence.test.ts`):**
- `src/checker/` NEVER imports anything from `src/producer/` or `src/app/`, and stays restricted to `src/common/`, `'saxes'`, and `'pdfjs-dist'` (plus `checker.worker.ts` importing internal `src/checker/*`).
- **`src/producer/` must NOT import `pdfjs-dist` either** (or fail any independence test if kept parser-clean): PDF raster rendering for `pages_needing_ocr` lives in `src/app/pdf-raster.ts` on the app/raster helper side and transfers raw `Uint8ClampedArray` RGBA pixel frames to `src/producer/pdf-ocr.worker.ts`. That guarantees Producer and Checker share zero PDF rasterization or parsing helpers inside `src/producer/` vs `src/checker/`, and keeps `pdfjs-dist` out of `src/producer/`'s package allowlist!
- **Exporters (`src/producer/local-exporters.ts`)** use `jszip` and `pdf-lib` (both already on Producer's allowed packages list in `tests/unit/independence.test.ts:95`!).

### 6.2 DOM-Free Rust WASM Core (`crates/redline-pdf-core/`)
Built explicitly via **`npm run build:pdf-wasm`** (`cargo build --target wasm32-unknown-unknown --release` + `wasm-bindgen --target web`, with `opt-level = "s"`, `lto = true`, `codegen-units = 1`, `strip = true`, `panic = "abort"`), outputting artifacts directly into **`public/pdf-wasm/`**. Compiled `public/pdf-wasm/` outputs (~`6.12 MiB` raw / ~`1.62 MiB` Brotli) are **checked into Git** and only regenerated when `crates/redline-pdf-core/` changes, so `npm run build`, Playwright E2E, and Cloudflare Workers Builds require zero Rust toolchain!

1. **Upstream `firecrawl/pdf-inspector` v1.27.2 + Verified MIT Patch:**
   - Apply `spike/pdf-inspector-cid-space-fix.patch` via vendored/patched MIT source under `crates/vendor/pdf-inspector/` (updating `Cargo.toml` `[patch.crates-io]` so `cargo test` and `build:pdf-wasm` are reproducible offline when Rust crates are cached/vendored). Resolves real space CID from `/ToUnicode` before assuming CID `32`/`3`.
2. **Extended `lopdf` Sidecar Analysis:**
   - **Mode-3 (`3 Tr`) Stale OCR Detection:** Walks page content streams (`PdfOperations`) tracking graphics text rendering mode (`Tr`). Any page where `3 Tr` draws significant text (>30 bytes) flags `OCR_REASON_INVISIBLE_TEXT_LAYER`, discards those invisible text items from trusted digital text, and schedules the page in `pages_needing_ocr`.
   - **Vector Primitives:** Extracts vertical/horizontal vector ruling lines and rectangles (`PdfRect` / `PdfLine`) to stabilize ruled-table detection across edits.
   - **Per-Page Non-Text Graphics Fingerprint (`visual_fingerprint`):** Computes a deterministic SHA-256/FNV digest per page covering image XObject digests/dimensions, Form XObject hashes, shading operators, and non-text vector paths (excluding thin horizontal text underline/table rules). Used during `create` to skip pixel-diffing on unchanged born-digital text pages in ~0 ms.
3. **Unified Canonical IR Extensions (`ir.rs`):**
   - Document streams: `SectionStream::Body` and `SectionStream::Footnotes` (plus stripped `HeaderFooter` margin tokens tracked separately with page & bbox metadata for coverage accounting, not emitted into body diff).
   - Structured blocks: `Paragraph` (heading level, list prefix, page/bbox spans), `Table` (rows × cells, page/bbox), `Token` (`raw`, `normalized`, `page`, `x`, `y`, `w`, `h`, `font_size`, `bold`, `italic`, `caps`, `source: NativePdf | Ocr | Docx`, `confidence`).
   - Page classification report: `page_count`, `pages_needing_ocr` (`page`, `reasons`: `scanned` | `low_text` | `invisible_text_layer`), `has_tr3_pages`, and per-page `visual_fingerprint`.
4. **Stage 2A Structural Reconstructions Baked In:**
   - **Footnote Zone Separation:** On pages containing a lower-third horizontal rule (short width ~15%–45% of column, or font size ≤ 88% of median body font size + leading footnote digit marker `1`, `2`, ... with superscript/newline start), move those lines into `SectionStream::Footnotes` ordered monotonically by page & index. Diff `Body ↔ Body` independently of `Footnotes ↔ Footnotes`, then emit footnotes as an ordered trailing section in the Flowing Redline. *(Verified in Stage 2A `task-697`: this eliminates the `28.892×` NVCA SPA reflow churn and aligns with DOCX `word/footnotes.xml`.)*
   - **Borderless Two-Column Definitions Detector:** Before running newspaper multi-column splitting on a page, detect vertical bands of Y-aligned key/value pairs (short left column term inside quotes / title-case beside wrapped right-column text beginning with `"means"`, `"shall mean"`, etc.). Emit as logical 2-column table rows (`term | definition`) so reflowing across a page boundary preserves exact row order (`CTA` Model Agreement fix).
   - **Margin & OCR Edge Stripping:** Digit-run normalization (`normalize_margin_signature`, normalizing `"1.5A25 of 79"` → `"#.#a# of #"`) across ≥40% of pages (`>= 3` pages), plus standalone `"Page N"` / `"- N -"` header/footer line removal in top/bottom 11% margin bands on single appended OCR pages (`cat4-03` fix).
   - **Styled Case Normalization + Move Detection:**
     - Myers word-level diff via `similar`, pairing contiguous equal sequences of length ≥ 6 tokens appearing in both `Deleted` and `Inserted` streams (≥ 85% token-sequence similarity after whitespace/case normalization) into `MoveFrom` ↔ `MoveTo`.
     - Pure case-only shifts (`The Assets` vs `THE ASSETS` caused by Word `<w:caps/>` or PDF all-caps headings) where underlying casefolded words match are marked unchanged (avoiding Word↔PDF noise).
   - **Page-Mapping Table (`page_map`):** Maps each Original page to its nearest matching Modified page (using anchor hashes of uniquely occurring body phrases) to drive aligned side-by-side rendering, gate Visual Pixel Diff page pairs, and detect inserted/deleted pages in **Original Pages** view.

### 6.3 Producer DOCX → IR Extractor (`src/producer/docx-to-ir.ts`)
- Reuses Redline's proven `src/producer/original-reader.ts` and `src/producer/accept-changes.ts` (and `jszip`) so `.docx` uploads in Word↔PDF mode already arrive in the Rust Canonical IR JSON with:
  - Tracked changes cleanly accepted (consistent with Redline's rule when uploading tracked `.docx` files),
  - Resolved `numbering.xml` clause numbers (`Clause 14.1`, `(a)`, `(i)`),
  - `<w:caps/>` flags preserved on runs,
  - Tables emitted row-by-row,
  - `word/footnotes.xml` and `word/endnotes.xml` routed cleanly into `SectionStream::Footnotes` (instead of trailing blobs mismatched against PDF bottom-of-page footnotes),
  - Running `header*.xml` / `footer*.xml` routed to metadata rather than body flow.

### 6.4 Lazy Client-Side OCR Pipeline (`src/producer/pdf-ocr.worker.ts` + `src/app/pdf-raster.ts`)
- **Offline / CI Asset Staging (`scripts/copy-wasm.mjs` & `scripts/fetch-ocr-models.mjs`):**
  - `scripts/copy-wasm.mjs` (runs purely offline during `predev` and `prebuild`) copies `onnxruntime-web`'s **`ort-wasm-simd-threaded.wasm` (`14,848,852` B)** and `ort-wasm-simd-threaded.mjs` from `node_modules/onnxruntime-web/dist/` into git-ignored `public/ocr-wasm/` — explicitly omitting `jsep.wasm` (`29 MB`) and `asyncify.wasm` (`28 MB`).
  - `scripts/fetch-ocr-models.mjs` resolves Apache-2.0 `PP-OCRv6 Small` (`pp-ocrv6_small_det.onnx` `9,880,512` B, `pp-ocrv6_small_rec.onnx` `21,159,378` B, `ppocrv6_dict.txt` `74,947` B; git-ignored `public/ocr-models/v1/`) using a **3-tier lookup** with mandatory pinned SHA-256 verification:
    1. Valid SHA-256 files already in `public/ocr-models/v1/`,
    2. Local cache `.cache/ocr-models/` or `REDLINE_OCR_MODELS_DIR` environment directory (enabling completely offline/air-gapped sandboxes),
    3. Direct HTTPS fetch from pinned `GreatV/oar-ocr` `v0.7.0` GitHub Release URLs.
  - `prebuild` runs `scripts/fetch-ocr-models.mjs` strictly and fails the build if any file in `dist/` reaches `>= 25 MiB` (`26,214,400` B). `predev` passes `--allow-missing` so non-OCR local dev and offline unit test runs work cleanly even if GitHub Releases is unallowlisted/unreachable.
  - `.gitignore` excludes `public/ocr-models/` and `public/ocr-wasm/` (matching `public/wasm/`), while `public/_headers` serves `/ocr-models/*` and `/ocr-wasm/*` with `Cache-Control: public, max-age=31536000, immutable` and `/pdf-wasm/*` with `Cache-Control: public, max-age=0, must-revalidate`.
- **Execution Flow (Only when `pages_needing_ocr.length > 0`):**
  1. `src/app/pdf-raster.ts` opens the PDF using `pdfjs-dist` and renders **only** the requested page numbers at `~216 DPI` (`scale = 3.0`, bounded by max dimension `3600px` for memory safety).
  2. `pdf-ocr.worker.ts` checks Cache API (`redline-ocr-models-v1`) for all three Small model files; if missing or SHA-256 fails, streams `fetch('/ocr-models/v1/...')` with `ReadableStream` byte-progress callbacks and writes validated bytes into Cache API before creating `InferenceSession` (`executionProviders: ['wasm']`, `numThreads: 1`).
  3. **Lightweight Pre-OCR Deskew:** Runs projection-profile skew estimation across `[-5°, +5°]` (0.5° step) on the binary luminance map; rotates image in-memory only when estimated skew magnitude ≥ `0.75°`, correcting rotated scans like `cat3-01`.
  4. **PP-OCRv6 Small Detection + Recognition:** Keeps Stage 2A's verified BGR normalization, `960px` max side det scaling, morphological box expansion, and **`MAX_REC_WIDTH = 4096`** crop limit (preventing horizontal squeeze on 8pt legal footnotes), outputting `OcrPageInput` tokens with PDF-point bounding boxes (`x`, `y`, `w`, `h`, `confidence`) back to Rust WASM `merge_ocr_pages`.

### 6.5 Local Document Generators & Fingerprint-Gated Visual Pixel Diff
- **Word Static Redline Generator (`src/producer/local-exporters.ts`):** Builds a clean OOXML `.docx` (`jszip`) from the finalized Flowing Redline IR (`word/document.xml`, `word/footnotes.xml`, `word/styles.xml`, `[Content_Types].xml`, `_rels/.rels`) using Redline's canonical Litera styles (Cover page + legend + counts; blue `0000FF` double underline; red `FF0000` strikethrough; green `008000` double strikethrough/underline), schema-compatible with `npm run test:schema`. Built eagerly inside `create`.
- **Flowing Redline PDF Generator (`src/producer/local-exporters.ts`):** Uses `pdf-lib` (`StandardFonts.TimesRoman` / `TimesRomanBold` / `TimesRomanItalic` with WinAnsi character sanitization fallback for rare non-WinAnsi glyphs) to render crisp US Letter / A4 paginated flowing redline pages (Cover page + legend + Body + Footnotes) drawing actual colored text spans, underline/double-underline strokes, and strikethrough strokes so Redline's existing `checker/changed-pages.ts` can cut **Changed Pages Only** with zero special-casing. Built eagerly inside `create`.
- **Annotated Original PDF Generator (`src/producer/local-exporters.ts`):** Built lazily on first click for `pdf · annotated original`. Opens the uploaded target PDF (Modified for PDF↔PDF; uploaded PDF for Word↔PDF) with `pdf-lib`, prepends the Summary Cover Page, stamps translucent blue (`#5585FF`, alpha ~`0.22`) highlight rectangles over inserted words, translucent red (`#FF5A5C`, alpha ~`0.22`) boxes/badges + clean side-margin summary callouts for deletions, and amber (`#D97706`) outline boxes for Visual Pixel Diff regions.
- **Fingerprint-Gated Streaming Visual Pixel Diff (`src/app/pdf-visual-diff.ts`):** Runs during `create` for PDF↔PDF comparisons:
  1. Walks matched `(origPage, modPage)` pairs from `page_map`: pairs where `visual_fingerprint` is identical AND neither page required OCR are skipped immediately in ~0 ms.
  2. Only differing or OCR-scanned pairs (plus any unmatched inserted/deleted page that displays whole-page figure badges) are rendered sequentially **one pair at a time** at `150 DPI` (`scale ≈ 2.083`, reusing OCR canvases if already available, freeing canvases immediately after clustering). If `> 5` pairs enter pixel diffing, `#loading` reports live visual progress (`Checking page visuals M of N`) alongside Cancel.
  3. Applies coarse integer pixel shift alignment (`±8 px` search over downsampled grayscale projection), masks out dilated text bounding rectangles (plus margin strips) so pure text reflow creates **zero** visual false positives, and clusters remaining non-text pixel differences into filtered `VisualDiffBox[]` (`page_orig`, `page_mod`, `bbox`, `changed_pixel_count`).

### 6.6 Independent Checker & Honest Tier (`src/checker/pdf-compare-check.ts`)
Maintains Redline's strict separation rule (`tests/unit/independence.test.ts`). The Checker never reads Producer JSON/tokens: it independently inspects both raw uploads (`pdfjs-dist` via `src/checker/pdf.ts` for PDFs; `saxes` via `src/checker/stories.ts` / `xml.ts` for `.docx`) and the actual generated output bytes (**`Flowing Redline PDF`** and **`Word Static Redline .docx`** eagerly during `create`; **`Changed Pages PDF`** and **`Annotated Original PDF`** on download click) before `src/app/flow.ts` releases them.

To verify **0-word scanned pages** (such as pure cursive wet-ink signature pages or blank separators) without violating file-only independence, the neutral orchestrator (`src/app/flow.ts`) records an app-observed **`ocrAudit`** (`original: Array<{ page: number; tokenCount: number }>`, `modified: Array<{ page: number; tokenCount: number }>`) as `pdf-ocr.worker.ts` finishes each page and passes it alongside `ComparisonDetails` and `visualAudit` (list of matched pairs scanned by visual diff) to the Checker.

| Check ID | Plain-English Check Title | Independent Verification Rule | Withholding Behavior |
| :--- | :--- | :--- | :--- |
| `pdf-cmp-orig-coverage` | *All readable text from the original document was accounted for* | Re-extracts original raw characters via PDF.js (skipping `3 Tr` / artifact text) or `saxes` (DOCX), re-reads `Word Static Redline .docx` & `Flowing Redline PDF`, and verifies deleted + kept text covers ≥99% of original non-margin characters. | Withholds all Phase 1 outputs if dropped text detected. |
| `pdf-cmp-mod-coverage` | *All readable text from the modified document was accounted for* | Same independent check verifying inserted + kept text in `Word Static Redline .docx` & `Flowing Redline PDF` covers ≥99% of modified non-margin characters. | Withholds all Phase 1 outputs if dropped text detected. |
| `pdf-cmp-ocr-coverage` | *Every scanned or hidden-layer page was scanned by offline OCR* | Checker inspects raw PDFs independently via PDF.js (`OPS.setTextRenderingMode` for `3 Tr`, image/low-text heuristics): confirms every required page appears in `ocrAudit` (including 0-word signature/blank scans) and any `tokenCount > 0` OCR text is reflected in outputs. | Withholds if any scanned/`3 Tr` page was skipped. |
| `pdf-cmp-consistency` | *Cover-page counts and exported files match the displayed redline* | Independently reads `Flowing Redline PDF` (PDF.js) and `Word Static Redline .docx` (`saxes`), checking cover counts, zero leftover raw tracked-change markup, and red/blue/green change styling match. | Withholds failing export(s). |
| `pdf-cmp-visual` | *Every page with differing non-text graphics was checked visually* | *(PDF↔PDF only)* Uses Checker's `pdf.ts` (`shapes` / `picture` stream extraction) independently across matched pairs and verifies every pair with differing non-text graphics was covered by `visualAudit`. | Flags warning / withholds Visual Diff guarantee. |
| `pdf-cmp-boxes` | *Every page highlight box stays inside its page and matches its word* | *(On Annotated PDF click)* Confirms `Annotated Original PDF` has `N+1` pages (cover + target pages) and all stamped highlight/amber rects fall within page bounds. | Withholds `Annotated Original PDF`. |
| `changed-pages-kept` / `changed-pages-true` | *(Existing `changed-pages.ts` checks reused verbatim)* | *(On Changed Pages click)* Verifies `Flowing Redline · Changed Pages PDF` against eager-checked `Word Static Redline .docx` and `Flowing Redline PDF`. | Withholds `Changed Pages PDF`. |

Checker report header and cover-page badge explicitly state: **`Verification: Character & Visual Coverage Verified (Layout Reconstructed)`** — never *"Mathematically Verified"*.

---

## 7. Stage 2C Delivery Plan & Acceptance Criteria

Phase 1 implementation breaks cleanly into four reviewable PRs into `main` (each requiring independent adversarial review + owner approval before merge):

1. **PR A (`phase1-rust-wasm-core`):**
   - `crates/redline-pdf-core/` (patched `pdf-inspector` MIT crate, `lopdf` `3 Tr` + vector primitives + `visual_fingerprint`, footnote stream separation, 2-col definitions row alignment, margin/caps normalization, move detection, `page_map`), checked-in `public/pdf-wasm/` (`npm run build:pdf-wasm`), `src/producer/docx-to-ir.ts`, and unit/corpus benchmarks.
2. **PR B (`phase1-client-ocr`):**
   - `scripts/copy-wasm.mjs` (`ort-wasm-simd-threaded.wasm` `< 25 MiB`), `scripts/fetch-ocr-models.mjs` (3-tier cache/env/GitHub fetch + SHA-256 + `PP-OCRv6 Small` `< 25 MiB` guard), `public/_headers` caching rules, `src/app/pdf-raster.ts`, `src/producer/pdf-ocr.worker.ts` (Cache API persistence, deskew, `4096px` crops, streaming progress + Cancel), and unit/Playwright lazy-load tests proving `0 B` transfer on born-digital PDFs & warm cache.
3. **PR C (`phase1-checker-and-exporters`):**
   - `src/producer/local-exporters.ts` (eager Word Static Redline `.docx` + Flowing Redline PDF; lazy Changed-Pages PDF + Annotated Original PDF), `src/checker/pdf-compare-check.ts` + `tests/unit/pdf-compare-checker.test.ts` (full sabotage suite), and `src/app/flow.ts` Phase 1 gating (`ocrAudit`, `visualAudit`) + `independence.test.ts` updates.
4. **PR D (`phase1-workspace-ui`):**
   - `app.html` + `src/main.ts` + `src/app/redline-view.ts` + `src/app/pdf-visual-diff.ts` (`.pdf` upload & encryption refusal, OCR notice/progress/ETA/Cancel, Dual Viewer opening on Flowing Redline with nudge banner + Original Pages + Visual Pixel Diff toggle & unified navigation, 4 local exports, updated privacy notices/docs, full Playwright E2E suite).

### Quantitative Stage 2C Exit Criteria
- **Zero regressions:** All existing Word↔Word tests (`npm test`, `npm run test:schema`, `npm run test:pdf`, `npm run test:worker`, `npm run test:e2e`) continue passing 100%.
- **Digital PDF↔PDF accuracy:** `≥ 95%` recall, `≤ 1.5×` median over-marking (`0.0%` running margin noise) across born-digital commercial leases & contracts including footnoted reflow (NVCA SPA `cat1-06` and CTA `cat1-01` targets brought in-band via footnote separation & definitions row alignment).
- **Word↔PDF accuracy:** `≥ 95%` recall, `≤ 2.0×` over-marking via `src/producer/docx-to-ir.ts` + separated `Footnotes` stream.
- **Offline OCR & Privacy Invariants:** **0 B** OCR transfer on born-digital PDFs; **0 B** warm Cache API repeat run; **0** external network calls (`connect-src 'self'`); **0** PDF comparison bytes uploaded to `/api/pdf` or any external host; every `dist/` asset strictly **< 25 MiB**.
- **Checker Rigor:** `tests/unit/independence.test.ts` passes cleanly; `tests/unit/pdf-compare-checker.test.ts` catches every sabotaged output (dropped PDF page, dropped scanned page, skipped `3 Tr` page, dropped word, swapped del/ins color, wrong cover count, truncated Annotated PDF, omitted visual-diff page).

---

## 8. Left to the Builder

The following implementation details are intentionally left to the Stage 2C engineering plans and builder:
- Exact Rust module breakdown and serialization schema field names inside `crates/redline-pdf-core/`.
- Exact deskew search grid granularity and pixel-diff morphological clustering grid/threshold constants (so long as they suppress reflow noise while surfacing wet-ink signatures and stamps).
- Exact CSS class names, colors matching dark/light UI tokens in `src/app/styles/workspace.css`, and responsive breakpoints for Dual Viewer stacking.
- Exact pagination line-wrapping helper metrics inside `pdf-lib` for the local Flowing Redline PDF generator.

---

## 9. Engineering Calls Made After Builder Check

After dispatching an independent software-engineer Builder Check on this spec, we settled four implementation/UX details explicitly so the Stage 2C build plan stays unambiguous:
1. **Fingerprint-Gated Streaming Visual Pixel Diff during `create`:** Instead of blindly rendering all 200+ pages of a 100-page contract upfront or hiding visual diffs until clicking `Original Pages`, the Rust pass fingerprints non-text graphics per page so untouched text pages take ~0 ms and only pages with images/drawings or OCR run streaming 1-pair-at-a-time pixel diffs before results appear. `[Visual diff]` defaults to **`On`** when `visualCount > 0` and **`Off`** otherwise.
2. **Eager Check on Lightweight Outputs, Lazy Build on Heavy Target PDFs + App OCR Audit:** `Word Static Redline (.docx)` and `Flowing Redline PDF` are built and Checker-verified inside `create` (preserving strict file-only Checker independence before the viewer opens), while `Changed Pages PDF` and `Annotated Original PDF` build and verify lazily on download click. To let the Checker verify 0-word wet-ink signature/blank scans cleanly without trusting Producer metadata, `src/app/flow.ts` passes a neutral app-observed `ocrAudit` and `visualAudit` directly into the Checker.
3. **Zero-Rust CI/Cloudflare Builds & Offline-Safe Model Staging:** `public/pdf-wasm/` (`~6.12 MiB`) is rebuilt manually via `npm run build:pdf-wasm` (`cargo build` + `wasm-bindgen --target web`) and checked into Git so Playwright/Cloudflare need no Rust toolchain, while `public/ocr-models/v1/` (`31.11 MB` git-ignored) resolves from local cache / env dir / pinned GitHub Release with `--allow-missing` during non-OCR `predev`.
4. **Unified Navigation When Only Visual Differences Exist:** On contracts with `0` wording edits and `≥ 1` visual change (e.g., a signed execution copy), `Flowing Redline` flags the visual differences in its banner, `Original Pages` keeps changed-page filtering + `[↑ ↓]` stepping active across those visual boxes, and `Annotated Original PDF` stays enabled for download.
