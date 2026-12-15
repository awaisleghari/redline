# Phase 1 Implementation Resume State

> **Purpose:** Self-contained recovery & handoff file for any fresh agent session picking up Phase 1 (Stage 2C) after an allowance/quota pause or VM reset. Contains exact committed state, verified test numbers, all architectural rulings, deferred minor items to triage, and exact copy-paste resume steps.

- **Current Status:** **PR D (`phase1-workspace-ui`) — Tasks 9–12 complete, independently reviewed, fixed, and verified on commit `4215af3`; PR [#55](https://github.com/awaisleghari/redline/pull/55) opened and awaiting owner merge approval.**
- **Approved Design Spec:** [`docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md) (`9eec571`)
- **Stage 2C Implementation Plan:** [`docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md) (`56907a7`)
- **Stage 2A Spike Reference:** Branch `spike/phase1-pdf-compare` (`2d197fa`) — [`spike/BENCHMARK_REPORT.md`](file:///home/antigravity/awaisleghari/redline/spike/BENCHMARK_REPORT.md) & [`spike/pdf-inspector-cid-space-fix.patch`](file:///home/antigravity/awaisleghari/redline/spike/pdf-inspector-cid-space-fix.patch)
- **Active Branch:** `phase1-workspace-ui` (pushed to `origin/phase1-workspace-ui`, branched from `origin/main` `20cc437`, verified on `4215af3`)
- **Exact Next Step:** Merge PR [#55](https://github.com/awaisleghari/redline/pull/55) once approved by the owner, then verify live deployment and kick off any post-Phase-1 work from updated `main`.

---

## PR Status Overview

| PR | Branch | Tasks | Status | PR URL | Notes |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **PR A** | `phase1-rust-wasm-core` | Tasks 1–3 | **Merged** (`4e6cdbb`) | [#52](https://github.com/awaisleghari/redline/pull/52) | `public/pdf-wasm/pdf_compare_wasm_bg.wasm` = `6,366,053` B (`6.07 MiB`) |
| **PR B** | `phase1-client-ocr` | Tasks 4–5 | **Merged** (`8345e89`) | [#53](https://github.com/awaisleghari/redline/pull/53) | Offline ORT WASM (`14.16 MiB`) + `PP-OCRv6 Small` lazy Cache API worker |
| **PR C** | `phase1-checker-and-exporters` | Tasks 6–8 | **Merged** (`20cc437`) | [#54](https://github.com/awaisleghari/redline/pull/54) | Local exporters + Independent Checker + `flow.ts` fail-closed gating |
| **PR D** | `phase1-workspace-ui` | Tasks 9–12 | **Opened — awaiting owner merge approval** | [#55](https://github.com/awaisleghari/redline/pull/55) | Visual Pixel Diff + Dual Viewer + Docs + Playwright E2E (`4215af3`) |

---

## Completed & Verified Work on `phase1-rust-wasm-core`

- [x] **Design Spec & Plan (`docs/phase1-pdf-compare-design` merged into this branch):** `9eec571`, `56907a7`
- [x] **Task 1 (`17a880f`, `b8a37fa`) — Reviewed & Approved (Fix Round 1 clean):**
  - Cleanly vendored MIT `pdf-inspector` v1.27.2 (`crates/vendor/pdf-inspector/`, only `Cargo.toml`, `LICENSE`, `src/`, `external/`) with Stage 2A CID `/ToUnicode` space-width fix in `src/extractor/fonts.rs`.
  - DOM-free Rust crate `crates/redline-pdf-core/` (`ir.rs`, `pdf_extract.rs`, `lib.rs`) with Mode-3 (`3 Tr`) invisible OCR layer detection (page streams + Form XObjects + inherited `/Pages` `/Resources`), vector tables, signed `detect_column_gutter`, and per-page FIPS 180-4 `visual_fingerprints`.
  - Reproducible build script `scripts/build-pdf-wasm.mjs` (`"build:pdf-wasm"` in `package.json`), independence-safe JS/TS wrapper in `src/producer/pdf-wasm/`, checked-in `< 25 MiB` `.wasm` in `public/pdf-wasm/pdf_compare_wasm_bg.wasm`.
- [x] **Task 2 (`efcf2c5`) — Reviewed & Approved on first pass:**
  - `crates/redline-pdf-core/src/{layout_reconstruct.rs,diff.rs}` + `tests/diff_accuracy.rs` + `tests/unit/pdf-core-wasm.test.ts`.
  - Borderless 2-col definitions row alignment (before `detect_column_gutter`), lower-third footnote separator rules + separate `footnote_blocks` stream diffing, `merge_ocr_pages` with top/bottom 11% OCR margin stripping, Myers word diff (`similar`) + case-only folding (`<w:caps/>`), `>= 6` token / `>= 0.85` clause move pairing (`move_from` / `move_to`), and DP/LCS `page_map`.
- [x] **Task 3 (`50143f8`) — Reviewed & Approved on first pass:**
  - `src/producer/docx-to-ir.ts` reusing `src/common/zip.ts`, `src/producer/accept-changes.ts`, and `src/producer/original-reader.ts` cleanly without duplicating OOXML parsing.
  - `src/producer/pdf-protocol.ts` (flat snake_case serde parity + forward `VisualDiffBox` type for PR C), `src/producer/pdf-compare.worker.ts` (explicit `/pdf-wasm/pdf_compare_wasm_bg.wasm` init URL), `src/producer/pdf-compare-client.ts`, and `tests/unit/docx-to-ir.test.ts`.

### Verification Evidence Captured on Commit `34b1a82`
- `cargo test --manifest-path crates/redline-pdf-core/Cargo.toml`: **`22/22 passed` (`7` lib + `6` `diff_accuracy.rs` + `9` `pdf_probe.rs`), `0` warnings**.
- `npm run typecheck`: **exit `0`**.
- `npm test`: **`32/32` files, `874/874` tests passed** (includes `independence.test.ts` `25/25`, `pdf-core-wasm.test.ts` `3/3`, `docx-to-ir.test.ts` `7/7`, and all Word↔Word tests).
- `npm run build`: **exit `0` (`3.04s`)**, `public/pdf-wasm/pdf_compare_wasm_bg.wasm` = `6,366,053` B (`~6.07 MiB`, strictly `< 25 MiB`).
- Local real-contract spot benchmark (`npx tsx` vs git-ignored Stage 2A corpus, Run 2 Spike → PR A Production WASM):
  - `cat1-01-cta-24p`: over-marking `3.328× → 1.377×` (`96.23%` recall)
  - `cat1-06-nvca-spa-107p`: over-marking `28.892× → 6.030×` (`99.01%` recall; `119` footnotes separated)
  - `cat1-07-sba-lpa-119p` (89p): **`100.0%` recall**, `102` ins / `0` del / `0` footnote churn
  - `cat4-01-word-vs-pdf-24p` (Word↔PDF): over-marking `4.957× → 1.557×` (`96.23%` recall)
  - `cat4-02-word-vs-pdf-52p` (Word↔PDF): over-marking `16.319× → 10.425×` (`99.06%` recall, `9` moves paired)

---

## Completed & Verified Work on `phase1-client-ocr` (PR B — [#53](https://github.com/awaisleghari/redline/pull/53))

- [x] **Task 4 (`243da9e`) — Offline ORT WASM, 3-Tier SHA-256 Model Staging & `< 25 MiB` Build Guard:**
  - Installed MIT `onnxruntime-web@1.31.1`, git-ignored `public/ocr-models/`, `public/ocr-wasm/`, `.cache/`, added Cloudflare headers in `public/_headers` for `/pdf-wasm/*`, `/ocr-wasm/*`, `/ocr-models/*`.
  - Updated `scripts/copy-wasm.mjs` to stage **only** `ort-wasm-simd-threaded.wasm` (`14,848,852` B) and `.mjs` (`24,738` B) into `public/ocr-wasm/`.
  - Created `scripts/fetch-ocr-models.mjs` (3-tier lookup with mandatory SHA-256 verification before caching) and `scripts/check-asset-sizes.mjs` (`postbuild` guard forbidding any `dist/` file `>= 26,214,400` B or `.jsep.wasm` / `.asyncify.wasm`).
  - Extended `tests/unit/{fetch-ocr-models,deploy-config,independence}.test.ts` (Producer allows `'onnxruntime-web'`; Checker allowlist strictly `['saxes', 'pdfjs-dist']`).
- [x] **Task 5 (`839da47`) — App Rasterizer, Pure OCR Preprocess, Lazy Cache-API Worker & Cancel:**
  - `src/app/pdf-raster.ts`: App-layer `pdfjs-dist` rasterizer (`~216 DPI`, `3600px` max side) for `pages_needing_ocr` only.
  - `src/producer/pdf-ocr-preprocess.ts`: projection-profile `[-5°, +5°]` skew estimator, `0.75°`-gated `deskewRgba` + reverse `unrotateBoxToPage`, DBNet `960px` input prep, `MAX_REC_WIDTH = 4096` batching, and CTC decoder.
  - `src/producer/pdf-ocr.worker.ts` & `src/producer/pdf-ocr-client.ts`: lazy `'onnxruntime-web/wasm'` Web Worker (`numThreads = 1`, `simd = true`, `proxy = false`), SHA-256 verification before Cache API persistence (`redline-ocr-models-v1`), streamed download + page ETA progress, and clean `AbortSignal` cancellation + recovery.
  - Tests: `tests/unit/ocr-preprocess.test.ts` (`6/6`) and real production-CSP Playwright spec `tests/e2e/pdf-ocr-lazy.spec.ts` (`4/4`).

### Verification Evidence Captured on Commit `839da47`
- `npm run typecheck`: **exit `0`**.
- `npm run build` (+ `postbuild` `check-asset-sizes.mjs`): **exit `0` (`3.10s`)**, `110` built files verified strictly `< 25 MiB` (`26,214,400` B).
- `npm test`: **`34/34` files, `885/885` tests passed** (`298.25s`).
- Playwright E2E (**`104/104` total passed** across all 4 specs on `839da47`):
  - `tests/e2e/large-document.spec.ts` + `pages.spec.ts` + `pdf-ocr-lazy.spec.ts`: **`19/19` passed** (`1.3m`).
  - `tests/e2e/compare.spec.ts` (`--workers=2`): **`85/85` passed** (`8.3m`; single earlier flake on `compare.spec.ts:479` during combined timeout run passed standalone `1/1` in `14.5s` and `85/85` cleanly).
- **`PR B Independent Reviewer`** (`research` subagent): **APPROVED (`0` Critical, `0` Important)**. Non-blocking Minor notes (for optional cleanup only if touching those files):
  - `src/producer/pdf-ocr-client.ts:127-130`: `onError` could also terminate/null `this.worker` on fatal worker `ErrorEvent`.
  - `scripts/fetch-ocr-models.mjs:91,104`: restrict `rmSync` eviction on hash mismatch strictly to `cacheDir` (skip mutating `repoPrivateModels`).
  - `public/_headers:28-30`: remember to version `/ocr-wasm/` subpath or switch to `must-revalidate` before future `onnxruntime-web` upgrades.

---

## Completed & Verified Work on `phase1-checker-and-exporters` (PR C — [#54](https://github.com/awaisleghari/redline/pull/54))

- [x] **Task 6 (`73b9199`) — 100%-Local Browser Exporters (`src/producer/local-exporters.ts`):**
  - `buildStaticRedlineDocx`: JSZip `.docx` writer using standard Litera colors (`CHANGE_STYLE` / `COVER_STYLE`), honest `PDF_COMPARE_VERIFICATION_LINE`, zero tracked changes (`<w:ins>`/`<w:del>`/`<w:moveFrom>`/`<w:moveTo>`), valid OOXML sections/styles/numbering compatible with `makeChangedPagesPdf` and `checkChangedPages`.
  - `buildFlowingRedlinePdf`: `pdf-lib` PDF writer with WinAnsi sanitization (`sanitizeWinAnsi`), summary cover page, and real underline/strikethrough change strokes.
  - `buildAnnotatedOriginalPdf`: `pdf-lib` PDF writer prepending summary cover page and stamping semi-transparent highlights clamped strictly inside `MediaBox ∩ CropBox` even on visual-only diffs (`textChanges === 0`).
  - Added Phase 1 local static sample (`phase1-local-static.output-static.docx`) to `scripts/schema-check.ts` and tests in `tests/unit/local-exporters.test.ts`.
- [x] **Task 7 (`a792401`, `82c5d3f`) — Independent Phase 1 Checker (`src/checker/pdf-compare-check.ts`):**
  - Strict Producer/Checker separation (`tests/unit/independence.test.ts` passes `25/25`): imports only `saxes`, `pdfjs-dist` (`readPdf`, extended with `invisibleCharCounts`), and `src/checker/` helpers (`readStories`, `CHAR.isText`, `leftoverTrackedChanges`, `structureProblems`).
  - Extended `src/checker/report.ts` (`PDF_COMPARE_TIER`, `PDF_COMPARE_CHECKS`, `OutputKind`, `CheckId`, `reportAsText`), `src/checker/protocol.ts`, `src/checker/index.ts`, `src/checker/checker.worker.ts`, and `src/checker/checker-client.ts`.
  - Enforces all 6 checks (`pdf-cmp-orig-coverage`, `pdf-cmp-mod-coverage`, `pdf-cmp-ocr-coverage`, `pdf-cmp-consistency`, `pdf-cmp-visual`, `pdf-cmp-boxes`), rejects `Mathematically Verified`, aligns margin stripping (`>= 2` active pages, top/bottom 12% line boxes, standalone page numbers, X-gap spacing) with Rust `pdf_extract.rs`, and excludes synthetic `⟦...⟧` markers via `CHAR.isText`.
- [x] **Task 8 (`4025fb2`, `82c5d3f`) — Fail-Closed Phase 1 Flow Orchestration (`src/app/flow.ts`):**
  - Added `runPdfComparison` (app-observed `ocrAudit` without inventing `tokenCount: 0` for dropped pages, `visualAudit`, `targetSide`, `AbortSignal` handling, and `review('pdf-compare', ...)` release gating) and `runAnnotatedOriginalPdf` (`options?: AnnotatedFlowOptions` for `targetSide` / `visualChangeCount`, `review('annotated-original-pdf', ...)`).
  - Preserved all Word↔Word flows (`runComparison`, `runPdf`, `runChangedPages`) untouched; `src/main.ts` and live UI untouched until PR D.

### Verification Evidence Captured on Commit `82c5d3f`
- `npm run typecheck`: **exit `0`**.
- `npm run test:schema`: **exit `0`** (`141 files validated with the Open XML SDK: 71 outputs (including Phase 1 local static redline), 70 uploads`; deliberately invalid control rejected).
- `npm run build` (+ `postbuild` `check-asset-sizes.mjs`): **exit `0` (`3.33s`)**, `108` built files verified strictly `< 25 MiB` (`26,214,400` B; largest is `21,159,378` B).
- `npm test`: **`37/37` files, `909/909` tests passed** (`0` failed, `0` skipped, `278.68s` — includes `independence.test.ts` `25/25`, `local-exporters.test.ts` `4/4`, `pdf-compare-checker.test.ts` `10/10`, `flow-pdf-compare.test.ts` `10/10`, `flow.test.ts` `28/28`, and all Word↔Word regression suites).
- **`PR C Fix Re-Reviewer`** (`research` subagent): **APPROVED (`0` Critical, `0` Important)**. Benign minor notes: `'#/#'.trim()` literal call at `src/checker/pdf-compare-check.ts:261`, `joinPdfLineChars(kept)` line-order whitespace note at `src/checker/pdf-compare-check.ts:384`.

---

## Completed & Verified Work on `phase1-workspace-ui` (PR D — [#55](https://github.com/awaisleghari/redline/pull/55))

- [x] **Task 9 (`3b18299`, `4215af3`) — Visual Pixel Diff Engine (`src/app/pdf-visual-diff.ts`):**
  - Fingerprint-gated pairwise page comparison streaming via a single async raster iterator per PDF side, white margin cropping (`7%` top/bottom, `4%` left/right), ±18 px vertical alignment, and flood-fill bounding box merging with `tests/unit/pdf-visual-diff.test.ts` (`4/4` passed).
- [x] **Task 10 (`b308a41`, `4215af3`) — PDF Upload Validation, Encryption Refusal & OCR Progress/Cancel:**
  - `src/app/validate-meta.ts`, `src/app/upload-inspect.ts` (including owner-locked `/Encrypt N 0 R` indirect ref refusal), `src/checker/pdf.ts` (`%PDF-` header scan in first 1024 bytes), `src/app/validate.ts`, `app.html`, `src/main.ts`, `tests/unit/validate.test.ts` (`18/18` passed).
- [x] **Task 11 (`391ac94`, `4215af3`) — Dual Interactive Viewer & Unified Visual Navigation (`src/app/pdf-flowing-view.ts`, `pdf-original-view.ts`, `pdf-viewer-state.ts`):**
  - Paginated Flowing Redline viewer + viewport-anchored **Inspect on original page** pill (`position: absolute` inside `#doc`) + side-by-side Original Pages viewer with A4/Letter/custom page overlay scaling, unified Next/Prev stops across text and visual-only changes, clickable `.rl-word-card` cards, lazy `pdfjs-dist` dynamic imports in `src/main.ts`, and 4 local exports + plain-English report; `tests/unit/pdf-viewer-state.test.ts` (`6/6` passed).
- [x] **Task 12 (`9492131`, `4215af3`) — Docs, Privacy Copy, Flowing Pagination Fix & Full E2E:**
  - Updated `index.html`, `docs.html`, `app.html`, all 7 docs articles under `src/app/docs/articles/`, `PLAN.md`, `tests/e2e/compare.spec.ts` (`.pdf` accept checks), and created `tests/e2e/pdf-compare.spec.ts` (`4` end-to-end scenarios covering born-digital PDF, Word↔PDF + encrypted refusal, mixed scanned OCR + Cache API + visual-only signature navigation, and mid-OCR cancel/Word reset).

### Verification Evidence Captured on Commit `4215af3`
- `npm run typecheck`: **exit `0`**.
- `npm run test:schema`: **exit `0`** (`141 files validated with the Open XML SDK: 71 outputs (including Phase 1 local static redline), 70 uploads`; deliberately invalid control rejected).
- `npm run build` (+ `postbuild` `check-asset-sizes.mjs`): **exit `0` (`5.13s`)**, lazy PDF modules split `dist/assets/app-*.js` down to `277.56 kB` (`gzip: 79.87 kB`); **`119` built files verified strictly `< 25 MiB` (`26,214,400` B)**.
- `npm test`: **`39/39` files, `921/921` tests passed** (`0` failed, `0` skipped, `319.37s`).
- Playwright E2E (**`108/108` passed**, `0` failures across all 5 E2E specs on `4215af3`):
  - `tests/e2e/pages.spec.ts` (`14`) + `pdf-ocr-lazy.spec.ts` (`4`) + `pdf-compare.spec.ts` (`4`) + `large-document.spec.ts` (`1`): **`23/23` passed** (`2.1m`).
  - `tests/e2e/compare.spec.ts` (`--workers=1 --shard=1/2` and `--shard=2/2`): **`43/43` + `42/42` = `85/85` passed** (`4.7m` + `5.3m`).
- `npm run test:worker`: **`3/8` passed**, `5/8` Docker-proxy route tests returned `502` / `0` running containers (`workerd` <-> Docker bridge kernel limitation in this VM sandbox, already noted in `PLAN.md`).

---

## Binding Pre-Flight Rulings & Deferred Minor Items

### Rulings Made (Keep Consistent Across PR D)
1. **Flat snake_case JSON schema (`ir.rs` ↔ `pdf-protocol.ts`):** `CanonicalDoc`, `IrBlock`, `IrToken`, `PdfAnalysis`, `OcrPageNeed`, `PageFingerprint`, `OcrPageInput`, `PdfCompareOutput`, `DiffHunk`, `DiffCounts`, `PageMatch`, `RenderedRedlineBlock`, `PageBox`, plus forward `VisualDiffBox`.
2. **Independence-safe WASM loader (`scripts/build-pdf-wasm.mjs`):** Stripped `new URL('pdf_compare_wasm_bg.wasm', import.meta.url)` inside `src/producer/pdf-wasm/pdf_compare_wasm.js` (throws if `module_or_path` omitted) so `tests/unit/independence.test.ts` does not mistake it for an external package import. Callers pass `/pdf-wasm/pdf_compare_wasm_bg.wasm` URL (browser) or buffer (Node tests).
3. **Clean `pdf-inspector` vendoring:** Copied only `Cargo.toml`, `LICENSE`, `src/`, `external/` (never Cargo `target/`) and ignored `crates/**/target/` in `.gitignore`.
4. **Word↔PDF Producer reuse:** `src/producer/docx-to-ir.ts` reuses `accept-changes.ts` and `original-reader.ts` directly without touching existing Word↔Word behavior.
5. **Lazy ORT sub-path import & App raster boundary:** `src/producer/pdf-ocr.worker.ts` dynamically imports ONLY `'onnxruntime-web/wasm'` (never default `'onnxruntime-web'`) so `.jsep.wasm`/`.asyncify.wasm` never bundle; PDF.js rasterization lives strictly in `src/app/pdf-raster.ts`.
6. **Honest Phase 1 Tier & `targetSide` (`PR C`):** Phase 1 Checker enforces `'Verified Character & Visual Coverage (Layout Reconstructed)'` and refuses `'Mathematically Verified'`; `PdfFlowResult['released']` exposes `targetSide` (`'original' | 'modified'`) and `runAnnotatedOriginalPdf` accepts `options?: AnnotatedFlowOptions`.
7. **Main Workspace Bundle Code-Splitting (`PR D`):** `src/main.ts` dynamically imports PDF UI/visual-diff/raster modules so initial load on Word↔Word comparisons stays `~277.56 kB` (`79.87 kB` gzip) with zero `pdfjs-dist` eagerly bundled.

### Deferred Minor Items From PR A (`phase1-rust-wasm-core`) Reviews
- **Task 1:**
  - `pdf_extract.rs`: ignore non-`0..=7` `Tr` operands & add `cur_pt -> subpath_start` segment on `s`/`b`/`b*`.
  - `scripts/build-pdf-wasm.mjs`: assert `'Pass wasm module_or_path explicitly'` exists after regex replace.
  - `ir.rs`: avoid double `normalize_token_text` call inside `make_tokens_for_text`.
  - `pdf_probe.rs`: optional extra coverage for `'`/`"`/`TJ` `3 Tr`, rotated pages, inline `BI` images.
- **Task 2:**
  - `layout_reconstruct.rs`: refine borderless 2-col `pending_left` quote/bold check, `RightOnly` gap segmentation, and `prose_like_left_count` vs `max_left_words` alignment; deduplicate repeating OCR margins after horizontal line bucketing. (`get_inheritable_box` already normalizes page height bounds.)
  - `diff.rs`: review `best_aligned_subspan` 24-match cap and `page_count == 1` guard in DOCX↔PDF `build_page_map`.
- **Task 3:**
  - `docx-to-ir.ts`: filter unreferenced footnotes after `<w:del>` acceptance when `footnoteReference`s exist, and emit `footnote_blocks` in `refOrder` appearance order; align `outlineLvl` 1–9 vs 1–6 and respect paragraph `<w:outlineLvl w:val="9"/>` override; skip `<w:del>`/`<w:moveFrom>` in `collectEmbeddedTextBoxes` and unwrap inline `mc:AlternateContent` inside `<w:r>`.

---

## Exact Pickup Prompt / Steps for Next Session

1. Verify branch & local state:
   ```bash
   git status --short   # expect only untracked `spike/` (never stage `spike/`)
   git log -n 6 --oneline
   ```
2. **PR A ([#52](https://github.com/awaisleghari/redline/pull/52)) — Merged (`4e6cdbb`).**
3. **PR B ([#53](https://github.com/awaisleghari/redline/pull/53)) — Merged (`8345e89`).**
4. **PR C ([#54](https://github.com/awaisleghari/redline/pull/54)) — Merged (`20cc437`).**
5. **PR D ([#55](https://github.com/awaisleghari/redline/pull/55)) — Opened & Awaiting Owner Merge Approval.**
6. **Once PR D is merged into `main`:**
   - Pull updated `main`: `git fetch origin main && git checkout main && git pull --ff-only origin main`.
   - Verify live deployment on `https://useredline.dev` (if allowlisted) or ask owner to confirm deploy/smoke test.
