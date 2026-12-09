# Phase 1: Client-Side PDF-to-PDF & Word-to-PDF Comparison Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Deliver 100%-client-side PDF-to-PDF and Word-to-PDF legal comparison across four sequentially reviewable PRs (PR A–PR D) with zero server uploads, lazy offline `PP-OCRv6 Small` OCR, Dual Viewer, four local browser exports, and an independent Checker.

**Architecture:** A DOM-free Rust WASM core (`crates/redline-pdf-core/` using patched MIT `pdf-inspector` + `lopdf` + `similar`) parses PDF layout, detects `3 Tr` / vector tables / page graphics fingerprints, reconstructs flowing body/footnote streams and 2-column definitions rows, and runs word diffing + move detection. Word inputs reuse `src/producer/` OOXML readers (`docx-to-ir.ts`); scanned pages run `PP-OCRv6 Small` (`onnxruntime-web` SIMD) lazily inside a Cache-API-backed worker; `pdf-visual-diff.ts` streams pixel diffs on graphics-differing pairs; an independent `pdfjs-dist`/`saxes` Checker gates both eager (`Word Static Redline`, `Flowing Redline PDF`) and lazy (`Changed Pages PDF`, `Annotated Original PDF`) outputs before `src/app/flow.ts` releases them.

**Tech Stack:** Rust (`wasm32-unknown-unknown`, `wasm-bindgen 0.2.130`, `pdf-inspector 1.27.2` MIT patched, `lopdf 0.45`, `similar 2.7`), TypeScript, Vite, `onnxruntime-web` (MIT), Apache-2.0 `PP-OCRv6 Small`, `pdf-lib`, `jszip`, `pdfjs-dist`, `saxes`, Vitest, Playwright.

**Spec:** [`docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md)

---

## Global Constraints

- `app.html` CSP keeps `connect-src 'self'` (dev `ws://localhost:*` stripped on Vite build); zero external APIs, zero AI/LLMs, zero `/api/pdf` uploads for Phase 1.
- Every static file under `dist/` MUST be strictly `< 25 MiB` (`26,214,400` B). Bundle **ONLY** `ort-wasm-simd-threaded.wasm` (`14,848,852` B) + `.mjs`; forbid `ort-wasm-simd-threaded.jsep.wasm` (`29 MB`) and `ort-wasm-simd-threaded.asyncify.wasm` (`28 MB`).
- Pinned Apache-2.0 `PP-OCRv6 Small` files (`GreatV/oar-ocr` `v0.7.0`, git-ignored under `public/ocr-models/v1/`):
  - `pp-ocrv6_small_det.onnx` (`9,880,512` B): `sha256: d73e0058b7a8086bbd57f3d10b8bcd4ff95363f67e06e2762b5e814fe9c9410e`
  - `pp-ocrv6_small_rec.onnx` (`21,159,378` B): `sha256: 5435fd747c9e0efe15a96d0b378d5bd157e9492ed8fd80edf08f30d02fa24634`
  - `ppocrv6_dict.txt` (`74,947` B): `sha256: b5f2bfe2bdd9448429e3e82b51c789775d9b42f2403d082b00662eb77e401c5d`
- `ort.env.wasm.numThreads = 1` + SIMD (no `COOP`/`COEP` headers required); `MAX_REC_WIDTH = 4096`.
- `MAX_FILE_BYTES = 25 * 1024 * 1024` (`25 MB`) per upload slot.
- Producer/Checker independence (`tests/unit/independence.test.ts`): `src/checker/` imports ONLY `src/common/`, `'saxes'`, `'pdfjs-dist'`; `src/producer/` NEVER imports `src/checker/`, `src/app/`, `'pdfjs-dist'`, or paths outside `src/` (generated Rust WASM glue lives in `src/producer/pdf-wasm/`, fetching `/pdf-wasm/pdf_compare_wasm_bg.wasm` at runtime).
- All new dependencies MUST be MIT / Apache-2.0 / MPL-2.0 / BSD (zero new AGPL).
- Existing Word↔Word (`docx-docx`) behavior stays 100% untouched (*"Mathematically Verified"*). Phase 1 verification badge MUST read **`Verification: Character & Visual Coverage Verified (Layout Reconstructed)`**.
- Each Stage 2C PR (PR A–PR D) branches cleanly from `main`, passes all checks + independent review, and waits for owner approval before merge.

## Review Focus

1. **Encrypted, corrupt, or zero-page PDF upload** → refused immediately on selection in plain English without dirtying slots or enabling Compare (`Task 10`).
2. **Reversed Word↔PDF directionality (`original.pdf` vs `modified.docx` + pre-existing tracked changes)** → deletion/insertion polarity matches `original → modified`, tracked changes are accepted with `TRACKED_NOTICE`, and Original Pages annotates the uploaded `.pdf` with Word-side diff callouts (`Tasks 3 & 11`).
3. **Signatures-only execution PDF (`textChanges === 0 && visualCount > 0`)** → `Flowing Redline` displays visual-only banner and `0 / 0`, `Original Pages` defaults `[Visual diff: On]` with active `[Changed pages]` + `[↑ ↓]` jumping straight to the signed/stamped page, `Flowing · Changed Pages PDF` stays cleanly disabled, and `Annotated Original PDF` remains downloadable with amber markers (`Tasks 6, 9, 11`).
4. **Mid-OCR Cancel and 0-word cursive/blank scanned pages** → Cancel aborts worker cleanly while preserving both chosen files; a 0-word scanned page passes `pdf-cmp-ocr-coverage` via `ocrAudit`, whereas any silently skipped scanned or `3 Tr` page fails (`Tasks 5, 7, 8, 10`).
5. **Switching between PDF and Word comparisons mid-session & Cloudflare 25 MiB asset regression** → `clearResults()` removes all Phase 1 banners/toggles when reverting to Word↔Word; `deploy-config.test.ts` and `scripts/check-asset-sizes.mjs` fail the build if any `dist/` asset reaches `>= 25 MiB` or CSP relaxes (`Tasks 4 & 12`).

---

## File Structure Map

| File | Milestone | Responsibility |
| :--- | :---: | :--- |
| `crates/vendor/pdf-inspector/**` | PR A | Vendored MIT `pdf-inspector` v1.27.2 + CID `/ToUnicode` space-width fix |
| `crates/redline-pdf-core/{Cargo.toml,src/*.rs}` | PR A | DOM-free Rust WASM core: `lopdf` probes, IR, layout reconstruction, Myers+move diff, `page_map` |
| `scripts/build-pdf-wasm.mjs`, `src/producer/pdf-wasm/*`, `public/pdf-wasm/*` | PR A | Reproducible Rust→WASM build outputting JS glue (`src/producer/pdf-wasm/`) + checked-in `.wasm` |
| `src/producer/docx-to-ir.ts` | PR A | Producer OOXML→`CanonicalDoc` IR projection reusing `original-reader.ts` & `accept-changes.ts` |
| `src/producer/{pdf-protocol.ts,pdf-compare.worker.ts,pdf-compare-client.ts}` | PR A | Dedicated Producer PDF-compare Web Worker + typed client wrapper |
| `package.json`, `.gitignore`, `public/_headers` | PR B | `onnxruntime-web` dep, `build:pdf-wasm` script, git-ignored `ocr-*`, cache headers |
| `scripts/{copy-wasm.mjs,fetch-ocr-models.mjs,check-asset-sizes.mjs}` | PR B | Offline ORT WASM staging, 3-tier SHA-256 `PP-OCRv6 Small` staging, `< 25 MiB` guard |
| `src/app/pdf-raster.ts`, `src/producer/{pdf-ocr.worker.ts,pdf-ocr-client.ts}` | PR B | PDF.js page rasterizer (`app/`) + Cache API `PP-OCRv6 Small` deskew & `4096px` OCR worker |
| `src/producer/local-exporters.ts` | PR C | Browser-local `.docx` static redline, `Flowing Redline PDF`, and `Annotated Original PDF` builders |
| `src/checker/{pdf-compare-check.ts,report.ts,index.ts,protocol.ts,checker.worker.ts,checker-client.ts}` | PR C | Independent `pdfjs-dist`/`saxes` Phase 1 verification + sabotage-resistant check reports |
| `src/app/flow.ts` | PR C | `runPdfComparison` (eager verify + `ocrAudit`/`visualAudit`) & `runAnnotatedOriginalPdf` gating |
| `src/app/pdf-visual-diff.ts` | PR D | Fingerprint-gated streaming `150 DPI` pixel alignment, text-masking, amber box clustering |
| `src/app/{validate-meta.ts,upload-inspect.ts}` | PR D | `.pdf` validation, `%PDF-`/encryption refusal, pair-mode detection (`docx-docx`/`pdf-pdf`/`word-pdf`) |
| `src/app/{pdf-flowing-view.ts,pdf-original-view.ts}` | PR D | Dual Viewer renderers (max-12 LRU canvas cache, side-by-side spread, Word diff strip, amber overlay) |
| `app.html`, `src/main.ts`, `src/app/styles/workspace.css` | PR D | Auto-routing UI, OCR notice/progress/ETA/Cancel, Dual Viewer controls, 4 local exports |
| `index.html`, `src/app/docs/articles/*.html`, `PLAN.md` | PR D | Honest PDF comparison docs, zero-upload privacy notices, Stage 2C log |
| `tests/unit/*.test.ts`, `tests/e2e/{pdf-ocr-lazy,pdf-compare}.spec.ts` | PR A–D | Unit, Checker sabotage, Independence, `< 25 MiB` config, and Playwright E2E coverage |

---

## Milestone PR A (`phase1-rust-wasm-core`)

> Branch from `main`: `git checkout -b phase1-rust-wasm-core main`

### Task 1: DOM-Free Rust WASM Core Crate & Patched `pdf-inspector`

**Files:**
- Create: `crates/vendor/pdf-inspector/**` (MIT `pdf-inspector` v1.27.2 + CID space-width patch)
- Create: `crates/redline-pdf-core/Cargo.toml`
- Create: `crates/redline-pdf-core/src/{lib.rs,ir.rs,pdf_extract.rs}`
- Create: `scripts/build-pdf-wasm.mjs`
- Create: `src/producer/pdf-wasm/pdf_compare_wasm.js` & `pdf_compare_wasm.d.ts`
- Create: `public/pdf-wasm/pdf_compare_wasm_bg.wasm`
- Modify: `package.json` (`"build:pdf-wasm": "node scripts/build-pdf-wasm.mjs"`)
- Test: `crates/redline-pdf-core/tests/pdf_probe.rs`

**Interfaces:**
- Produces (WASM exports in `crates/redline-pdf-core/src/lib.rs`):
  - `analyze_pdf(bytes: &[u8]) -> Result<String, JsValue>` (returns serialized `PdfAnalysis`: `CanonicalDoc` IR + `pages_needing_ocr: OcrPageNeed[]` + `visual_fingerprints: PageFingerprint[]` + `has_tr3_pages: bool`)
  - `compare_docs(orig_json: &str, mod_json: &str, orig_ocr_json: Option<String>, mod_ocr_json: Option<String>) -> Result<String, JsValue>`
  - `CanonicalDoc { source_kind: DocKind, page_count: u32, body_blocks: Vec<IrBlock>, footnote_blocks: Vec<IrBlock>, stripped_margins: u32, raw_tokens: u32 }`
  - `OcrPageNeed { page: u32, reasons: Vec<OcrReason> }` where `OcrReason` includes `Scanned`, `LowText`, `InvisibleTextLayer` (`3 Tr`)
  - `PageFingerprint { page: u32, digest: String, has_raster_or_vector: bool }`

- [ ] **Step 1: Write failing Rust unit test for `3 Tr` detection, CID space-width extraction, and `visual_fingerprint` determinism**
  Create `crates/redline-pdf-core/src/ir.rs`, minimal `pdf_extract.rs`, and `crates/redline-pdf-core/tests/pdf_probe.rs` with tests:
  - `detects_mode3_invisible_text_and_ignores_stale_layer`: asserts `analysis.has_tr3_pages == true`, `analysis.pages_needing_ocr` includes `{ page: 1, reasons: [OcrReason::InvisibleTextLayer] }`, and stale `3 Tr` `"$250,000"` is absent from `body_blocks`.
  - `cid_tounicode_space_width_prevents_glued_words`: builds minimal Type0 PDF where CID `3` has width `750` (`'W'`) and CID `12` maps to `" "` with width `250`, asserts extracted text has spaces (`!token.raw.contains("TheStock")`).
  - `visual_fingerprint_ignores_pure_text_edits_and_catches_image_changes`: asserts two text-only PDFs with different text produce identical empty `visual_fingerprints[0].has_raster_or_vector == false` and different image XObjects produce different `digest`.

- [ ] **Step 2: Run Cargo test to confirm failure before implementation**
  Run: `cargo test --manifest-path crates/redline-pdf-core/Cargo.toml`
  Expected: FAIL (compile error / unimplemented functions).

- [ ] **Step 3: Vendor patched MIT `pdf-inspector`, implement `ir.rs`, `pdf_extract.rs`, and `scripts/build-pdf-wasm.mjs`**
  - Vendor `pdf-inspector 1.27.2` (MIT) into `crates/vendor/pdf-inspector/` with `spike/phase1-pdf-compare:spike/pdf-inspector-cid-space-fix.patch` applied (`crates/redline-pdf-core/Cargo.toml` uses `[patch.crates-io] pdf-inspector = { path = "../vendor/pdf-inspector" }`; `opt-level = "s"`, `lto = true`, `codegen-units = 1`, `strip = true`, `panic = "abort"`, `wasm-bindgen = "=0.2.130"`). Keep crate completely free of DOM/`web-sys` crates.
  - Implement `lopdf` sidecar in `pdf_extract.rs`: Mode-3 (`3 Tr`) scanner discarding invisible chars (>30 B threshold triggers `InvisibleTextLayer`), vector ruling line/rect extractor, and per-page `visual_fingerprint` digest (hashing non-text image XObjects, Form XObjects, shadings, and vector paths excluding thin horizontal text/table rules).
  - Create `scripts/build-pdf-wasm.mjs`: runs `cargo build --target wasm32-unknown-unknown --release --manifest-path crates/redline-pdf-core/Cargo.toml`, invokes `wasm-bindgen --target web`, places `pdf_compare_wasm.js` + `.d.ts` in `src/producer/pdf-wasm/` (rewriting default `.wasm` fetch URL to `'/pdf-wasm/pdf_compare_wasm_bg.wasm'`), and writes `.wasm` to `public/pdf-wasm/pdf_compare_wasm_bg.wasm` (asserting `< 25 MiB`). Add `"build:pdf-wasm"` script to `package.json`.

- [ ] **Step 4: Run Rust tests and build WASM bundle**
  Run: `cargo test --manifest-path crates/redline-pdf-core/Cargo.toml && npm run build:pdf-wasm`
  Expected: PASS (`3 passed; 0 failed`), `public/pdf-wasm/pdf_compare_wasm_bg.wasm` created (`< 8 MiB`), `src/producer/pdf-wasm/pdf_compare_wasm.js` generated.

- [ ] **Step 5: Commit Task 1**
  ```bash
  git add package.json crates/ scripts/build-pdf-wasm.mjs src/producer/pdf-wasm/ public/pdf-wasm/
  git commit -m "feat(phase1): add DOM-free Rust PDF core crate with patched pdf-inspector and build script"
  ```

---

### Task 2: Structural Reflow Reconstruction, Move Detection & `page_map`

**Files:**
- Create: `crates/redline-pdf-core/src/{layout_reconstruct.rs,diff.rs}`
- Modify: `crates/redline-pdf-core/src/{ir.rs,pdf_extract.rs,lib.rs}`
- Create: `tests/unit/pdf-core-wasm.test.ts`

**Interfaces:**
- Consumes: `CanonicalDoc` & `pdf_extract.rs` raw `PageElement`s
- Produces:
  - `PdfCompareOutput { orig_tokens: u32, mod_tokens: u32, body_hunks: DiffHunk[], footnote_hunks: DiffHunk[], counts: { insertions: u32, deletions: u32, moves: u32 }, page_map: PageMatch[], body_blocks: RenderedRedlineBlock[], footnote_blocks: RenderedRedlineBlock[] }`
  - `DiffHunk { op: 'equal' | 'insert' | 'delete' | 'move_from' | 'move_to', stream: 'body' | 'footnote', move_id?: u32, text: string, normalized: string, token_count: u32, orig_boxes: PageBox[], mod_boxes: PageBox[] }`
  - `PageMatch { orig_page?: u32, mod_page?: u32, kind: 'matched' | 'inserted_page' | 'deleted_page' }`

- [ ] **Step 1: Write failing Rust & Vitest unit tests pinning Stage 2A accuracy fixes**
  In `crates/redline-pdf-core/tests/diff_accuracy.rs` and `tests/unit/pdf-core-wasm.test.ts`, assert:
  - `footnote_stream_prevents_page_break_reflow_churn`: a 2-page synthetic footnoted PDF pair where inserting a 12-word body sentence pushes 4 paragraphs past bottom-of-page footnote `"1 Drafting Note..."` detects ONLY the 12-word insertion (`deletions === 0`, `insertions === 12`).
  - `borderless_two_column_definitions_stay_row_aligned`: a 2-page PDF pair with a borderless key/value definitions block (`"Affiliate" | means any entity...`) straddling a page break matches `Word`'s row-by-row order with zero column-first scrambling.
  - `digit_run_margin_and_single_ocr_page_number_stripping`: strips `"Version 1.5A25 of 79"` across pages AND standalone `"Page 24"` in top/bottom 11% band of an OCR page (`margin_noise_tokens === 0`).
  - `caps_only_style_difference_is_ignored_and_clause_moves_pair`: `"THE ASSETS"` vs `"The Assets"` yields `0` edits; moving an 8-token clause across paragraphs emits `MoveFrom` + `MoveTo` (`moves === 1`) and populates `page_map` including inserted/deleted pages.

- [ ] **Step 2: Run tests to confirm failures**
  Run: `cargo test --manifest-path crates/redline-pdf-core/Cargo.toml && npx vitest run tests/unit/pdf-core-wasm.test.ts`
  Expected: FAIL (`layout_reconstruct` / `diff` logic incomplete).

- [ ] **Step 3: Implement `layout_reconstruct.rs` and `diff.rs` in `crates/redline-pdf-core/` and rebuild WASM**
  - `layout_reconstruct.rs`: (1) separate bottom-of-page footnote bands (lower-third short rule or font size `<= 0.88 * median_body_size` + leading numeric index) into `footnote_blocks` sorted by page + index; (2) detect Y-aligned 2-column definitions bands (short left key + wrapped right definition starting with `means`/`shall mean`) before newspaper column-split; (3) strip running headers/footers via `normalize_margin_signature` (`>= 40%` of pages when `>= 3` pages) plus top/bottom 11% band standalone `"Page N"` on OCR pages.
  - `diff.rs`: Myers word diff via `similar` independently on `Body ↔ Body` (case-insensitive normalized compare while preserving display text) and `Footnotes ↔ Footnotes`; post-pass move pairing on contiguous equal slices (`>= 6` tokens, `>= 85%` token overlap); anchor-phrase `page_map` builder producing `'matched' | 'inserted_page' | 'deleted_page'`.
  - Rebuild checked-in WASM via `npm run build:pdf-wasm`.

- [ ] **Step 4: Run Rust and Vitest suites to verify pass**
  Run: `cargo test --manifest-path crates/redline-pdf-core/Cargo.toml && npx vitest run tests/unit/pdf-core-wasm.test.ts`
  Expected: PASS across all Rust and Vitest cases.

- [ ] **Step 5: Commit Task 2**
  ```bash
  git add crates/redline-pdf-core/ src/producer/pdf-wasm/ public/pdf-wasm/ tests/unit/pdf-core-wasm.test.ts
  git commit -m "feat(phase1): add footnote stream separation, 2-col definitions alignment, move detection, and page_map"
  ```

---

### Task 3: Producer DOCX → IR Extractor, PDF Compare Worker & PR A Gate

**Files:**
- Create: `src/producer/docx-to-ir.ts`
- Create: `src/producer/{pdf-protocol.ts,pdf-compare.worker.ts,pdf-compare-client.ts}`
- Create: `tests/unit/docx-to-ir.test.ts`

**Interfaces:**
- Consumes: `src/producer/original-reader.ts` (`StyleSheet`, `Numbering`, paragraph bitmasks), `src/producer/accept-changes.ts`, `jszip`, `src/producer/pdf-wasm/pdf_compare_wasm.js`
- Produces:
  - `docxToCanonicalIr(docxBytes: Uint8Array): Promise<CanonicalDoc>`
  - `VisualDiffBox { orig_page?: number; mod_page?: number; bbox: { x: number; y: number; w: number; h: number }; changed_pixel_count: number }` (exported from `src/producer/pdf-protocol.ts`)
  - `PdfCompareClient`: `analyzePdf(bytes: Uint8Array): Promise<PdfAnalysis>`, `extractDocxIr(bytes: Uint8Array): Promise<CanonicalDoc>`, `compareIr(input: CompareIrInput): Promise<PdfCompareOutput>`, `terminate(): void`

- [ ] **Step 1: Write failing tests for `docxToCanonicalIr` and `PdfCompareClient`**
  Create `tests/unit/docx-to-ir.test.ts`:
  - `resolves_numbering_caps_tables_footnotes_and_accepts_tracked_changes`: builds a minimal `.docx` with `numbering.xml` (`1.1`, `(a)`), `<w:caps/>`, a 2-column table, a footnote in `word/footnotes.xml`, header text, and a `<w:ins>`/`<w:del>`; asserts `docxToCanonicalIr` emits resolved numbering strings, separates footnotes into `footnote_blocks`, keeps headers out of `body_blocks`, and reflects accepted tracked changes cleanly.
  - `reversed_word_vs_pdf_directionality_preserves_polarity`: compares `original.pdf` against `modified.docx` via `compare_docs` and verifies words only in `modified.docx` are `insert` (not `delete`).

- [ ] **Step 2: Run test to verify failure**
  Run: `npx vitest run tests/unit/docx-to-ir.test.ts`
  Expected: FAIL (`Cannot find module '../../src/producer/docx-to-ir'`).

- [ ] **Step 3: Implement `src/producer/docx-to-ir.ts`, `pdf-protocol.ts`, `pdf-compare.worker.ts`, and `pdf-compare-client.ts`**
  - `docx-to-ir.ts` unzips `.docx` via `jszip`, accepts revisions via `acceptChanges` when present, resolves styles/caps/numbering via `original-reader.ts`, emits `body_blocks` (headings, paragraphs, row-by-row tables) and `footnote_blocks` (`word/footnotes.xml` + `endnotes.xml`).
  - `pdf-compare.worker.ts` initializes WASM from `/pdf-wasm/pdf_compare_wasm_bg.wasm` and executes `analyze_pdf`, `docxToCanonicalIr`, and `compare_docs` off the main thread.

- [ ] **Step 4: Run PR A verification + independence check**
  Run: `npm run typecheck && npx vitest run tests/unit/docx-to-ir.test.ts tests/unit/pdf-core-wasm.test.ts tests/unit/independence.test.ts`
  Expected: PASS (`0` independence violations).

- [ ] **Step 5: Commit Task 3 & Execute PR A Gate**
  ```bash
  git add src/producer/ tests/unit/docx-to-ir.test.ts
  git commit -m "feat(phase1): add Producer DOCX-to-IR reuse and PDF compare worker (PR A)"
  ```
  - **PR A Gate:** Run `npm test && npm run build`, dispatch an independent `research` subagent review against PR A acceptance criteria, fix any real gap found, push `phase1-rust-wasm-core`, open **PR A**, and **wait for owner approval before merging to `main`**.

---

## Milestone PR B (`phase1-client-ocr`)

> Branch from updated `main`: `git checkout -b phase1-client-ocr main`

### Task 4: Offline ORT WASM Staging, 3-Tier Model Script & `< 25 MiB` Build Guard

**Files:**
- Modify: `package.json` (add `"onnxruntime-web"` dependency; add `predev`/`prebuild` steps calling `fetch-ocr-models.mjs` + `postbuild` calling `check-asset-sizes.mjs`)
- Modify: `.gitignore` (add `public/ocr-models/`, `public/ocr-wasm/`, `.cache/`)
- Modify: `public/_headers` (add `/ocr-models/*`, `/ocr-wasm/*`, `/pdf-wasm/*` headers)
- Modify: `scripts/copy-wasm.mjs` (copy ONLY `ort-wasm-simd-threaded.wasm` + `.mjs` into `public/ocr-wasm/`)
- Create: `scripts/{fetch-ocr-models.mjs,check-asset-sizes.mjs}`
- Create: `tests/unit/fetch-ocr-models.test.ts`
- Modify: `tests/unit/{deploy-config.test.ts,independence.test.ts}` (`independence.test.ts` Producer allowlist adds `'onnxruntime-web'` ONLY)

**Interfaces:**
- Produces: `public/ocr-wasm/ort-wasm-simd-threaded.{wasm,mjs}`, `public/ocr-models/v1/{pp-ocrv6_small_det.onnx,pp-ocrv6_small_rec.onnx,ppocrv6_dict.txt}`
- Env override supported by `fetch-ocr-models.mjs`: `REDLINE_OCR_MODELS_DIR` and CLI flag `--allow-missing`

- [ ] **Step 1: Write failing tests for asset size guard, SHA-256 staging, headers, and Producer/Checker allowlist**
  - `tests/unit/fetch-ocr-models.test.ts`: asserts SHA-256 verification succeeds from a temp `REDLINE_OCR_MODELS_DIR`, fails loudly on corrupted hash, respects `--allow-missing` when offline, and `check-asset-sizes.mjs` fails when a dummy file `>= 26_214_400` B exists in a temp `dist/` dir.
  - `tests/unit/deploy-config.test.ts`: asserts `public/_headers` includes immutable `Cache-Control` for `/ocr-models/*` and `/ocr-wasm/*` and `must-revalidate` for `/pdf-wasm/*`.

- [ ] **Step 2: Run tests to verify failure**
  Run: `npx vitest run tests/unit/fetch-ocr-models.test.ts tests/unit/deploy-config.test.ts`
  Expected: FAIL (missing scripts & headers).

- [ ] **Step 3: Install `onnxruntime-web` and implement staging scripts, `.gitignore`, and `public/_headers`**
  - Run `npm install onnxruntime-web` (MIT license) inside repo root.
  - Extend `scripts/copy-wasm.mjs` to copy **only** `ort-wasm-simd-threaded.wasm` (`14,848,852` B) and `ort-wasm-simd-threaded.mjs` to `public/ocr-wasm/`.
  - Write `scripts/fetch-ocr-models.mjs`: 3-tier lookup (`public/ocr-models/v1/` → `.cache/ocr-models/` or `REDLINE_OCR_MODELS_DIR` → pinned `GreatV/oar-ocr` `v0.7.0` URLs), strict SHA-256 verification against the pinned hashes in Global Constraints, supports `--allow-missing` for `predev` and strict mode for `prebuild`.
  - Write `scripts/check-asset-sizes.mjs`: walks `dist/` recursively and exits non-zero if any file is `>= 26_214_400` B (`25 MiB`) or if `.jsep.wasm` / `.asyncify.wasm` is present.
  - Update `tests/unit/independence.test.ts:95` to include `'onnxruntime-web'` in Producer's allowed packages (while Checker allowlist stays `['saxes', 'pdfjs-dist']`).

- [ ] **Step 4: Stage local cache and run tests + prod build check**
  Run: `REDLINE_OCR_MODELS_DIR=tests/fixtures/private/phase1-spike/models npx vitest run tests/unit/fetch-ocr-models.test.ts tests/unit/deploy-config.test.ts tests/unit/independence.test.ts && REDLINE_OCR_MODELS_DIR=tests/fixtures/private/phase1-spike/models npm run build`
  Expected: PASS and `dist/` build succeeds with all files `< 25 MiB`.

- [ ] **Step 5: Commit Task 4**
  ```bash
  git add package.json package-lock.json .gitignore public/_headers scripts/ tests/unit/
  git commit -m "feat(phase1): add offline ORT WASM staging, SHA-256 PP-OCRv6 Small script, and 25 MiB build guard"
  ```

---

### Task 5: App PDF Rasterizer, Cache-API Client OCR Worker, Cancel UX Hook & PR B Gate

**Files:**
- Create: `src/app/pdf-raster.ts`
- Create: `src/producer/{pdf-ocr.worker.ts,pdf-ocr-client.ts}`
- Create: `tests/unit/ocr-preprocess.test.ts`
- Create: `tests/e2e/pdf-ocr-lazy.spec.ts`

**Interfaces:**
- Consumes: `pdfjs-dist` (inside `src/app/pdf-raster.ts` ONLY — never in `src/producer/`), `onnxruntime-web` inside `pdf-ocr.worker.ts`
- Produces:
  - `renderPdfPagesToRgba(pdfBytes: Uint8Array, pageNumbers: number[], opts?: { targetDpi?: number; maxDim?: number }): AsyncGenerator<{ page: number; width: number; height: number; pdfWidthPt: number; pdfHeightPt: number; rgba: Uint8ClampedArray }>` (`src/app/pdf-raster.ts`)
  - `estimateSkewAngleDeg(luma: Uint8Array, width: number, height: number): number` & `deskewRgba(...)`
  - `PdfOcrClient`: `ocrPages(frames: ..., callbacks: { onDownloadProgress, onPageDone }, signal?: AbortSignal): Promise<{ pages: OcrPageInput[]; downloadedBytes: number; cacheHit: boolean }>`

- [ ] **Step 1: Write failing unit & Playwright lazy-load tests**
  - `tests/unit/ocr-preprocess.test.ts`: tests `estimateSkewAngleDeg` recovers a known `2.5°` rotated synthetic text block within `±0.5°`, does not rotate `< 0.75°`, and verifies BGR normalization + `MAX_REC_WIDTH = 4096` cropping helper preserves wide 8pt footnote crops cleanly.
  - `tests/e2e/pdf-ocr-lazy.spec.ts`: (a) born-digital PDF pair triggers **0** network requests matching `/ocr-models/|/ocr-wasm/`; (b) cold scanned PDF downloads `pp-ocrv6_small_*` once into Cache API (`redline-ocr-models-v1`) and emits download + per-page progress; (c) reload/second scanned run hits Cache API (`0` network model bytes); (d) triggering `AbortSignal` / Cancel terminates OCR cleanly without crashing.

- [ ] **Step 2: Run unit test to verify failure**
  Run: `npx vitest run tests/unit/ocr-preprocess.test.ts`
  Expected: FAIL (`Cannot find module '../../src/producer/pdf-ocr-client'`).

- [ ] **Step 3: Implement `src/app/pdf-raster.ts`, `src/producer/pdf-ocr.worker.ts`, and `src/producer/pdf-ocr-client.ts`**
  - `pdf-raster.ts` opens PDF via `pdfjs-dist`, renders only `pageNumbers` at `scale = 3.0` (`~216 DPI`, clamped `maxDim = 3600px`), transfers `rgba.buffer`.
  - `pdf-ocr.worker.ts` configures `ort.env.wasm.wasmPaths = '/ocr-wasm/'`, `numThreads = 1`, `simd = true`, checks Cache API (`redline-ocr-models-v1`) + SHA-256, streams `/ocr-models/v1/*` with `ReadableStream` progress when uncached, runs projection-profile `[-5°, +5°]` deskew when `|angle| >= 0.75°`, runs `PP-OCRv6 Small` det (`960px` max side) + rec (`MAX_REC_WIDTH = 4096`), and returns `OcrPageInput` tokens with PDF-point bounding boxes.

- [ ] **Step 4: Run PR B tests (including independence & Playwright lazy-load)**
  Run: `npm run typecheck && npx vitest run tests/unit/ocr-preprocess.test.ts tests/unit/independence.test.ts && npx playwright test tests/e2e/pdf-ocr-lazy.spec.ts`
  Expected: PASS (`0 B` OCR download on born-digital & warm Cache API).

- [ ] **Step 5: Commit Task 5 & Execute PR B Gate**
  ```bash
  git add src/app/pdf-raster.ts src/producer/pdf-ocr* tests/unit/ocr-preprocess.test.ts tests/e2e/pdf-ocr-lazy.spec.ts
  git commit -m "feat(phase1): add lazy PP-OCRv6 Small browser worker, deskew, Cache API persistence, and cancel support (PR B)"
  ```
  - **PR B Gate:** Run `npm test && npm run build && npm run test:e2e`, dispatch independent subagent review, push `phase1-client-ocr`, open **PR B**, and **wait for owner approval before merging to `main`**.

---

## Milestone PR C (`phase1-checker-and-exporters`)

> Branch from updated `main`: `git checkout -b phase1-checker-and-exporters main`

### Task 6: 100%-Local Browser Document Exporters (Static DOCX, Flowing PDF, Annotated Original PDF)

**Files:**
- Create: `src/producer/local-exporters.ts`
- Create: `tests/unit/local-exporters.test.ts`
- Modify: `scripts/schema-check.ts` (validate a sample static `.docx` produced by `buildStaticRedlineDocx` against Open XML XSD schemas)

**Interfaces:**
- Consumes: `VisualDiffBox` type exported from `src/producer/pdf-protocol.ts` (defined in Task 3 so PR C compiles before PR D), `PdfCompareOutput`, `src/producer/static-redline.ts` (`INSERTED_COLOR`, `DELETED_COLOR`, `FORMAT_CHANGE_FILL`, moved `'008000'`), `jszip`, `pdf-lib`
- Produces:
  - `buildStaticRedlineDocx(diff: PdfCompareOutput, meta: PdfExportMeta): Promise<Uint8Array>`
  - `buildFlowingRedlinePdf(diff: PdfCompareOutput, meta: PdfExportMeta): Promise<Uint8Array>`
  - `buildAnnotatedOriginalPdf(targetPdfBytes: Uint8Array, diff: PdfCompareOutput, visualBoxes: VisualDiffBox[], meta: PdfExportMeta): Promise<Uint8Array>`

- [ ] **Step 1: Write failing tests for all three local exporters**
  Create `tests/unit/local-exporters.test.ts`:
  - `static_docx_builds_cover_body_footnotes_and_litera_styles`: asserts valid ZIP (`word/document.xml`, `word/footnotes.xml`, cover legend text, `0000FF` `w:u w:val="double"`, `FF0000` `w:strike`, `008000` moved styling, zero `w:ins`/`w:del` tracked-change tags).
  - `flowing_pdf_draws_cover_and_colored_strokes_for_changed_pages_cutter`: asserts `pdf-lib` output starts with `%PDF-`, includes cover counts + `"Verification: Character & Visual Coverage Verified (Layout Reconstructed)"`, draws colored underline/strikethrough rules compatible with `src/producer/changed-pages.ts`.
  - `annotated_original_pdf_prepends_cover_and_bounds_highlights_even_when_visual_only`: stamps a 2-page target PDF producing a 3-page PDF, verifies highlight/amber rectangles stay within target page MediaBox even when `textChanges === 0 && visualBoxes.length === 1`.

- [ ] **Step 2: Run test & schema check to verify failure**
  Run: `npx vitest run tests/unit/local-exporters.test.ts`
  Expected: FAIL (`Cannot find module '../../src/producer/local-exporters'`).

- [ ] **Step 3: Implement `src/producer/local-exporters.ts` and hook sample check into `scripts/schema-check.ts`**
  - Generate valid OOXML `.docx` (`word/document.xml`, `word/footnotes.xml`, `word/styles.xml`, `[Content_Types].xml`, `_rels/.rels`) reusing Litera styles; handle WinAnsi sanitization cleanly in `pdf-lib` Flowing Redline & Annotated Original generators.

- [ ] **Step 4: Run exporter unit tests and OOXML schema validation**
  Run: `npx vitest run tests/unit/local-exporters.test.ts && npm run test:schema`
  Expected: PASS (`local-exporters.test.ts` & Open XML schema check pass with zero errors).

- [ ] **Step 5: Commit Task 6**
  ```bash
  git add src/producer/local-exporters.ts scripts/schema-check.ts tests/unit/local-exporters.test.ts
  git commit -m "feat(phase1): add 100%-local browser DOCX, Flowing PDF, and Annotated Original PDF exporters"
  ```

---

### Task 7: Independent Phase 1 Checker (`pdfjs-dist` + `saxes`) & Full Sabotage Suite

**Files:**
- Modify: `src/checker/report.ts` (add `PDF_COMPARE_CHECKS`: `'pdf-cmp-orig-coverage'`, `'pdf-cmp-mod-coverage'`, `'pdf-cmp-ocr-coverage'`, `'pdf-cmp-consistency'`, `'pdf-cmp-visual'`, `'pdf-cmp-boxes'`; `OutputKind` adds `'pdf-compare' | 'annotated-original-pdf'`; verification tier constant `PDF_COMPARE_TIER = 'Verified Character & Visual Coverage (Layout Reconstructed)'`)
- Create: `src/checker/pdf-compare-check.ts`
- Modify: `src/checker/{index.ts,protocol.ts,checker.worker.ts,checker-client.ts}`
- Create: `tests/unit/pdf-compare-checker.test.ts`

**Interfaces:**
- Consumes ONLY `src/common/`, `'saxes'`, `'pdfjs-dist'`, internal `src/checker/{pdf,stories,package,changed-pages,report}`
- Produces (re-exported via `src/checker/index.ts` so `src/app/flow.ts` and `src/app/pdf-visual-diff.ts` consume cleanly):
  - `OcrAuditEntry { page: number; tokenCount: number }`, `OcrAudit { original: OcrAuditEntry[]; modified: OcrAuditEntry[] }`, `VisualPairAudit { origPage?: number; modPage?: number; kind: 'matched' | 'inserted_page' | 'deleted_page' }`
  - `checkPdfCompare(input: PdfCompareCheckInput): Promise<CheckReport>`
  - `checkAnnotatedOriginalPdf(input: AnnotatedPdfCheckInput): Promise<CheckReport>`

- [ ] **Step 1: Write failing Checker sabotage test suite (`tests/unit/pdf-compare-checker.test.ts`)**
  Test all 8 sabotage cases (plus green baseline & reversed Word↔PDF baseline):
  1. Drops 1 paragraph / page of text from `Flowing Redline PDF` → **`pdf-cmp-orig-coverage` or `pdf-cmp-mod-coverage` FAILS**.
  2. Omits a scanned image-only page (including a 0-word wet-ink signature page) or `3 Tr` hidden-layer page from `ocrAudit` → **`pdf-cmp-ocr-coverage` FAILS**.
  3. Includes a 0-word scanned wet-ink signature page *in* `ocrAudit` → **`pdf-cmp-ocr-coverage` PASSES** cleanly.
  4. Tampers with cover-page count or injects leftover `<w:ins>` / swapped red↔blue color in `Word Static Redline .docx` → **`pdf-cmp-consistency` FAILS**.
  5. Omits a page pair carrying differing non-text `shapes`/`picture` operators (per `src/checker/pdf.ts`) from `visualAudit` → **`pdf-cmp-visual` FAILS**.
  6. Truncates a page or stamps out-of-bounds highlight coordinates in `Annotated Original PDF` → **`pdf-cmp-boxes` FAILS**.
  7. Report text (`reportAsText`) contains **`Verified Character & Visual Coverage (Layout Reconstructed)`** and NEVER contains `"Mathematically Verified"`.

- [ ] **Step 2: Run sabotage test suite to confirm failures**
  Run: `npx vitest run tests/unit/pdf-compare-checker.test.ts`
  Expected: FAIL (`checkPdfCompare` / `pdf-compare-check.ts` not implemented).

- [ ] **Step 3: Implement `pdf-compare-check.ts` and extend `report.ts`, `protocol.ts`, `checker.worker.ts`, `checker-client.ts`**
  - Read raw PDF bytes via `src/checker/pdf.ts` (`readPdf`, `OPS.setTextRenderingMode` `3 Tr` detector, `shapes`/`picture` diff check) and raw `.docx` bytes via `src/checker/stories.ts`; read output `Flowing Redline PDF` via PDF.js and `Word Static Redline .docx` via `saxes` without importing any `src/producer/` file.

- [ ] **Step 4: Run sabotage suite + strict `independence.test.ts`**
  Run: `npx vitest run tests/unit/pdf-compare-checker.test.ts tests/unit/independence.test.ts`
  Expected: PASS (`0` independence violations; every sabotaged artifact caught).

- [ ] **Step 5: Commit Task 7**
  ```bash
  git add src/checker/ tests/unit/pdf-compare-checker.test.ts
  git commit -m "feat(phase1): add independent Phase 1 Checker module and full sabotage test suite"
  ```

---

### Task 8: Phase 1 Flow Orchestration & Release Gating (`src/app/flow.ts`) & PR C Gate

**Files:**
- Modify: `src/app/flow.ts` (add `runPdfComparison`, `runAnnotatedOriginalPdf`, preserve `runComparison` / `runPdf` / `runChangedPages` unchanged for Word↔Word; support Phase 1 `runChangedPages` using `released.staticRedline` + `released.flowingPdf`)
- Create: `tests/unit/flow-pdf-compare.test.ts`

**Interfaces:**
- Produces in `src/app/flow.ts`:
  - `runPdfComparison(input: PdfFlowInput, deps: PdfFlowDependencies): Promise<PdfFlowResult>` (coordinates compare → lazy OCR + `ocrAudit` → visual diff + `visualAudit` → eager `Word Static Redline .docx` & `Flowing Redline PDF` → Checker `checkPdfCompare` gate before releasing outputs)
  - `runAnnotatedOriginalPdf(targetPdf: Uint8Array, diff: PdfCompareOutput, visualBoxes: VisualDiffBox[], details: ComparisonDetails, deps: AnnotatedFlowDependencies): Promise<Reviewed>`

- [ ] **Step 1: Write failing orchestration tests (`tests/unit/flow-pdf-compare.test.ts`)**
  - Verifies zero outputs are released when `checkPdfCompare` returns `passed: false`.
  - Verifies `ocrAudit` records `tokenCount: 0` cleanly for 0-word scanned pages and aborts cleanly via `AbortSignal` mid-OCR.
  - Verifies `runAnnotatedOriginalPdf` builds lazily and withholds output when `pdf-cmp-boxes` fails.

- [ ] **Step 2: Run test to verify failure**
  Run: `npx vitest run tests/unit/flow-pdf-compare.test.ts`
  Expected: FAIL (`runPdfComparison` not defined).

- [ ] **Step 3: Implement `runPdfComparison` and `runAnnotatedOriginalPdf` in `src/app/flow.ts`**
  - Keep existing Word↔Word `runComparison` untouched; route OCR page frames via injected rasterizer callback and record neutral `ocrAudit` / `visualAudit` before handing eager outputs to `checkPdfCompare`.

- [ ] **Step 4: Run PR C tests + full unit & independence check**
  Run: `npm run typecheck && npx vitest run tests/unit/flow-pdf-compare.test.ts tests/unit/flow.test.ts tests/unit/independence.test.ts`
  Expected: PASS.

- [ ] **Step 5: Commit Task 8 & Execute PR C Gate**
  ```bash
  git add src/app/flow.ts tests/unit/flow-pdf-compare.test.ts
  git commit -m "feat(phase1): add Phase 1 release-gated orchestration and lazy export verification (PR C)"
  ```
  - **PR C Gate:** Run `npm test && npm run test:schema && npm run build`, dispatch independent subagent review, push `phase1-checker-and-exporters`, open **PR C**, and **wait for owner approval before merging to `main`**.

---

## Milestone PR D (`phase1-workspace-ui`)

> Branch from updated `main`: `git checkout -b phase1-workspace-ui main`

### Task 9: Fingerprint-Gated Streaming Visual Pixel Diff Engine

**Files:**
- Create: `src/app/pdf-visual-diff.ts`
- Create: `tests/unit/pdf-visual-diff.test.ts`

**Interfaces:**
- Consumes: `PageMatch[]`, `PageFingerprint[]`, extracted text token boxes, `renderPdfPagesToRgba` (`150 DPI` / `scale ≈ 2.083`)
- Produces: `computeStreamingVisualDiff(origBytes: Uint8Array, modBytes: Uint8Array, analysisOrig: PdfAnalysis, analysisMod: PdfAnalysis, diff: PdfCompareOutput, callbacks?: { onProgress }, signal?: AbortSignal): Promise<{ boxes: VisualDiffBox[]; scannedPairs: VisualPairAudit[] }>`

- [ ] **Step 1: Write failing unit tests (`tests/unit/pdf-visual-diff.test.ts`)**
  - Skips identical-fingerprint pure-text pairs (rasterizer spy call count `=== 0`).
  - Suppresses moved text reflow noise by masking dilated text boxes while detecting an added dark ink stroke (synthetic signature patch) at `150 DPI` despite a `4px` page translation offset.
  - Handles signatures-only pair (`textChanges === 0`) returning `boxes.length >= 1`.

- [ ] **Step 2: Run test to verify failure**
  Run: `npx vitest run tests/unit/pdf-visual-diff.test.ts`
  Expected: FAIL (`Cannot find module '../../src/app/pdf-visual-diff'`).

- [ ] **Step 3: Implement `src/app/pdf-visual-diff.ts`**
  - Fingerprint gate skips matched pure-text pairs with equal `digest` and no OCR; streams candidate pairs sequentially at `150 DPI`, frees canvases per pair, performs `±8 px` integer translation alignment, masks dilated text boxes, clusters remaining differing pixels into `VisualDiffBox[]`.

- [ ] **Step 4: Run test to verify pass**
  Run: `npx vitest run tests/unit/pdf-visual-diff.test.ts`
  Expected: PASS.

- [ ] **Step 5: Commit Task 9**
  ```bash
  git add src/app/pdf-visual-diff.ts tests/unit/pdf-visual-diff.test.ts
  git commit -m "feat(phase1): add fingerprint-gated streaming visual pixel diff engine"
  ```

---

### Task 10: PDF Upload Inspection, Encryption Refusal & Lazy OCR Notice / Progress / Cancel UI

**Files:**
- Modify: `src/app/validate-meta.ts`
- Create: `src/app/upload-inspect.ts`
- Modify: `app.html` (`accept=".docx,.pdf,..."`, helper text, loading notice block, ARIA progress bar, Cancel button `#create-cancel`)
- Modify: `src/app/styles/workspace.css` (OCR notice, progress bar, cancel button styles)
- Modify: `src/main.ts` (wire upload routing + OCR notice/ETA calibration `12s/page -> running avg` + Cancel preserving files)
- Modify: `tests/unit/validate.test.ts`

**Interfaces:**
- Produces in `src/app/validate-meta.ts`:
  - `FileKind = 'docx' | 'pdf'` & `PairKind = 'docx-docx' | 'pdf-pdf' | 'word-pdf'`
  - `pairKindFor(orig: FileKind, mod: FileKind): PairKind`
  - Refusal copy for `.doc`, unsupported extensions, encrypted PDF (`"is password-protected. Please save an unlocked PDF copy and upload that."`), unreadable/0-page PDF

- [ ] **Step 1: Write failing unit tests in `tests/unit/validate.test.ts`**
  - Asserts `.pdf` acceptance, `.doc` / `.txt` / `>25 MB` / `0 B` refusals, `%PDF-` check with leading offset, encrypted PDF `/Encrypt` refusal wording, `pairKindFor` routing, and initial OCR countdown (`12 * pages`) + running-average calibration math.

- [ ] **Step 2: Run test to verify failure**
  Run: `npx vitest run tests/unit/validate.test.ts`
  Expected: FAIL (PDF rules / `pairKindFor` missing).

- [ ] **Step 3: Implement upload inspection, `app.html` loading notice / progress bar / Cancel, CSS, and `src/main.ts` OCR progress wiring**
  - Populate `#loading-ocr-notice` ONLY when `pages_needing_ocr.length > 0`; show Stage A download (`X / 29.7 MB`, skipped on cache hit), Stage B page scan (`Scanning page done of total`), large-scan warning when `K > 20`, Mode-3 (`3 Tr`) explanation note when present, dynamic ETA (`12s/page` then moving average), and `#create-cancel` preserving uploaded slots.

- [ ] **Step 4: Run tests to verify pass**
  Run: `npm run typecheck && npx vitest run tests/unit/validate.test.ts`
  Expected: PASS.

- [ ] **Step 5: Commit Task 10**
  ```bash
  git add src/app/validate-meta.ts src/app/upload-inspect.ts app.html src/app/styles/workspace.css src/main.ts tests/unit/validate.test.ts
  git commit -m "feat(phase1): add PDF upload validation, encryption refusal, and OCR progress/cancel UX"
  ```

---

### Task 11: Dual Interactive Viewer, Unified Navigation & 4 Local Browser Exports

**Files:**
- Create: `src/app/{pdf-flowing-view.ts,pdf-original-view.ts}`
- Modify: `app.html`, `src/app/styles/workspace.css`, `src/main.ts`
- Create: `tests/unit/pdf-viewer-state.test.ts`

**Interfaces:**
- Produces:
  - `renderFlowingRedlineView(...)`: paginated shadow/scoped Litera flowing view (`All/Changed`, `Dark/Light`, `prev/next` stop sync, footnotes trailing section, cover page)
  - `OriginalPagesView` (`src/app/pdf-original-view.ts`): lazy IntersectionObserver `pdfjs-dist` renderer with `MAX_CACHED_CANVASES = 12` LRU cache, PDF↔PDF aligned spread (`#FF5A5C` del / `#5585FF` ins / `#D97706` visual boxes), Word↔PDF annotated canvas + Word diff strip, unified `[All pages | Changed pages]` + `[↑ ↓]` including visual-only stops when `[Visual diff: On]`

- [ ] **Step 1: Write failing viewer & state reset unit tests (`tests/unit/pdf-viewer-state.test.ts`)**
  Assert:
  - `OriginalPagesView` LRU cache evicts oldest page entries beyond `MAX_CACHED_CANVASES = 12`.
  - Toolbar state resolves `[Visual diff: On]` default when `visualCount > 0`, `[All pages | Changed pages]` + `[↑ ↓]` step onto visual-only page stops when `textChanges === 0 && visualCount > 0`, and `clearResults()` switches back cleanly to `docx-docx` mode hiding all Phase 1 controls without stale state.

- [ ] **Step 2: Run test to verify failure**
  Run: `npx vitest run tests/unit/pdf-viewer-state.test.ts`
  Expected: FAIL (`Cannot find module '../../src/app/pdf-original-view'`).

- [ ] **Step 3: Implement `pdf-flowing-view.ts`, `pdf-original-view.ts`, toolbar controls, nudge banner, and 4 local exports in `main.ts`**
  - Opens on **Flowing Redline** first; shows `#ocr-visual-banner` when OCR ran or `visualCount > 0` with **`View Original Pages`** CTA.
  - Export menu exposes `pdf` (Flowing Redline PDF), `pdf-changed` (Changed Pages PDF, cleanly disabled if `textChanges === 0`), `pdf-annotated` (Annotated Original PDF, stays enabled on visual-only diffs), and `static` (Word Static Redline `.docx`), with Word↔Word tracked export hidden cleanly on PDF comparisons; updates `#section-changes` (`visual` card on PDF↔PDF), `#section-checks` badge (`Verified Character & Visual Coverage (Layout Reconstructed)`), and local zero-upload privacy footer copy.

- [ ] **Step 4: Run unit tests & build check**
  Run: `npm run typecheck && npx vitest run tests/unit/pdf-viewer-state.test.ts tests/unit/redline-look.test.ts && npm run build`
  Expected: PASS.

- [ ] **Step 5: Commit Task 11**
  ```bash
  git add src/app/pdf-flowing-view.ts src/app/pdf-original-view.ts app.html src/app/styles/workspace.css src/main.ts tests/unit/pdf-viewer-state.test.ts
  git commit -m "feat(phase1): add Dual Interactive Viewer, unified visual-diff navigation, and 4 local PDF exports"
  ```

---

### Task 12: Docs, Privacy Statements, `PLAN.md` Status Log, E2E Suite & PR D Gate

**Files:**
- Modify: `index.html`, `src/app/docs/articles/{overview,quick-start,supported-documents,reading-a-redline,downloads,the-checks,privacy}.html`, `PLAN.md`
- Create: `tests/e2e/pdf-compare.spec.ts`

- [ ] **Step 1: Write failing end-to-end Playwright test scenarios (`tests/e2e/pdf-compare.spec.ts`)**
  Cover:
  1. Born-digital reflow PDF↔PDF (with headers/footers & footnotes): opens Flowing Redline, `0 B` OCR network, switches to Original Pages, verifies downloads (`Flowing Redline PDF`, `Changed Pages PDF`, `Annotated Original PDF`, `Word Static Redline .docx`, `Check Report .txt`), and zero requests to `/api/pdf` or external hosts.
  2. Word↔PDF (plus reversed `.pdf` vs `.docx` with tracked changes) & encrypted PDF refusal message.
  3. Mixed digital + scanned signature PDF: shows OCR notice/progress/ETA, caches Small models on cold run (`0 B` on second run), displays nudge banner, and visual-only copy (`textChanges === 0, visualCount > 0`) navigates directly to wet-ink signature on Original Pages.
  4. Mid-OCR Cancel preserves uploads; switching back to Word↔Word comparison clears PDF controls cleanly.

- [ ] **Step 2: Run E2E spec to verify failure**
  Run: `npx playwright test tests/e2e/pdf-compare.spec.ts`
  Expected: FAIL.

- [ ] **Step 3: Update landing/docs privacy copy & `PLAN.md` Phase 1 entries cleanly**
  Update `supported-documents.html`, `downloads.html`, `the-checks.html`, `privacy.html`, `overview.html`, `quick-start.html`, `reading-a-redline.html`, `index.html`, and add concise Phase 1 completion entry to `PLAN.md` status log; fix any integration/layout details caught by Playwright.

- [ ] **Step 4: Run complete PR D verification suite**
  Run: `npm run test:all` (or `typecheck`, `test`, `test:schema`, `test:pdf`, `test:worker`, `test:e2e`, `build` + `check-asset-sizes.mjs` with `REDLINE_OCR_MODELS_DIR` cached)
  Expected: Zero failures across all Word↔Word regression suites and all new Phase 1 unit + E2E suites.

- [ ] **Step 5: Commit Task 12 & Execute PR D Gate**
  ```bash
  git add index.html src/app/docs/articles/ PLAN.md tests/e2e/pdf-compare.spec.ts
  git commit -m "feat(phase1): update docs/privacy notices and add full Phase 1 Playwright E2E suite (PR D)"
  ```
  - **PR D Gate:** Dispatch independent subagent review on full branch diff, fix any real findings, push `phase1-workspace-ui`, open **PR D**, and **wait for owner approval before merging to `main`**.
