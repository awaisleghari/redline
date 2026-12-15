# Phase 1 Implementation Resume State

> **Purpose:** Self-contained recovery & handoff file for any fresh agent session picking up Phase 1 (Stage 2C) after an allowance/quota pause or VM reset. Contains exact committed state, verified test numbers, all architectural rulings, deferred minor items to triage, and exact copy-paste resume steps.

- **Paused At:** **PR A (`phase1-rust-wasm-core`) — Tasks 1, 2 & 3 complete, individually reviewed, and verified (`34b1a82`); paused right when `PR A Whole-Branch Reviewer` hit `Individual quota reached` before opening PR A.**
- **Approved Design Spec:** [`docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md) (`9eec571`)
- **Stage 2C Implementation Plan:** [`docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md) (`56907a7`)
- **Stage 2A Spike Reference:** Branch `spike/phase1-pdf-compare` (`2d197fa`) — [`spike/BENCHMARK_REPORT.md`](file:///home/antigravity/awaisleghari/redline/spike/BENCHMARK_REPORT.md) & [`spike/pdf-inspector-cid-space-fix.patch`](file:///home/antigravity/awaisleghari/redline/spike/pdf-inspector-cid-space-fix.patch)
- **Active Branch:** `phase1-rust-wasm-core` (pushed to `origin/phase1-rust-wasm-core`)
- **Exact Next Step When Allowance Refreshes:** Run the final **PR A Whole-Branch Review** (and any fix wave if needed), open **PR A** against `main` via `gh pr create` (**wait for owner approval before merging**), then execute **PR B → PR C → PR D** per the plan.

---

## PR Status Overview

| PR | Branch | Tasks | Status | PR URL | Notes |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **PR A** | `phase1-rust-wasm-core` | Tasks 1–3 | **Code & Tests Done; Paused at Whole-Branch Review (quota)** | _Not opened yet_ | `public/pdf-wasm/pdf_compare_wasm_bg.wasm` = `6,366,053` B (`6.07 MiB`) |
| **PR B** | `phase1-client-ocr` | Tasks 4–5 | Pending PR A merge | _TBD_ | Offline ORT WASM (`14.16 MiB`) + `PP-OCRv6 Small` lazy Cache API worker |
| **PR C** | `phase1-checker-and-exporters` | Tasks 6–8 | Pending PR B merge | _TBD_ | Local exporters + Independent Checker + `flow.ts` gating |
| **PR D** | `phase1-workspace-ui` | Tasks 9–12 | Pending PR C merge | _TBD_ | Visual Pixel Diff + Dual Viewer + Docs + Playwright E2E |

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

## Binding Pre-Flight Rulings & Deferred Minor Items for PR A Final Review

### Rulings Made (Keep Consistent Across PR B–D)
1. **Flat snake_case JSON schema (`ir.rs` ↔ `pdf-protocol.ts`):** `CanonicalDoc`, `IrBlock`, `IrToken`, `PdfAnalysis`, `OcrPageNeed`, `PageFingerprint`, `OcrPageInput`, `PdfCompareOutput`, `DiffHunk`, `DiffCounts`, `PageMatch`, `RenderedRedlineBlock`, `PageBox`, plus forward `VisualDiffBox`.
2. **Independence-safe WASM loader (`scripts/build-pdf-wasm.mjs`):** Stripped `new URL('pdf_compare_wasm_bg.wasm', import.meta.url)` inside `src/producer/pdf-wasm/pdf_compare_wasm.js` (throws if `module_or_path` omitted) so `tests/unit/independence.test.ts` does not mistake it for an external package import. Callers pass `/pdf-wasm/pdf_compare_wasm_bg.wasm` URL (browser) or buffer (Node tests).
3. **Clean `pdf-inspector` vendoring:** Copied only `Cargo.toml`, `LICENSE`, `src/`, `external/` (never Cargo `target/`) and ignored `crates/**/target/` in `.gitignore`.
4. **Word↔PDF Producer reuse:** `src/producer/docx-to-ir.ts` reuses `accept-changes.ts` and `original-reader.ts` directly without touching existing Word↔Word behavior.

### Deferred Minor Items From Task 1–3 Reviews (Triage During PR A Whole-Branch Review)
- **Task 1:**
  - `pdf_extract.rs`: ignore non-`0..=7` `Tr` operands & add `cur_pt -> subpath_start` segment on `s`/`b`/`b*`.
  - `scripts/build-pdf-wasm.mjs`: assert `'Pass wasm module_or_path explicitly'` exists after regex replace.
  - `ir.rs`: avoid double `normalize_token_text` call inside `make_tokens_for_text`.
  - `pdf_probe.rs`: optional extra coverage for `'`/`"`/`TJ` `3 Tr`, rotated pages, inline `BI` images.
- **Task 2:**
  - **Check priority:** `layout_reconstruct.rs` guard negative `page_h < 0.0` / non-positive `op.height_pt <= 0.0` before `.clamp(0.0, page_h)` and OCR edge ratio checks.
  - `layout_reconstruct.rs`: refine borderless 2-col `pending_left` quote/bold check, `RightOnly` gap segmentation, and `prose_like_left_count` vs `max_left_words` alignment.
  - `layout_reconstruct.rs`: deduplicate repeating OCR margins after horizontal line bucketing rather than raw `OcrLineInput` fragments.
  - `diff.rs`: review `best_aligned_subspan` 24-match cap and `page_count == 1` guard in DOCX↔PDF `build_page_map`.
- **Task 3:**
  - `docx-to-ir.ts`: filter unreferenced footnotes after `<w:del>` acceptance when `footnoteReference`s exist, and emit `footnote_blocks` in `refOrder` appearance order; align `outlineLvl` 1–9 vs 1–6 and respect paragraph `<w:outlineLvl w:val="9"/>` override; skip `<w:del>`/`<w:moveFrom>` in `collectEmbeddedTextBoxes` and unwrap inline `mc:AlternateContent` inside `<w:r>`.
  - **Note (`⚠️`):** Real browser Web Worker instantiation (`pdf-compare.worker.ts`) is verified by TS/source checks and mocked unit tests in PR A; live browser Worker execution awaits PR D's Playwright suite (`src/main.ts` intentionally untouched in PR A).

---

## Exact Pickup Prompt / Steps for Next Session

1. Verify branch & local state:
   ```bash
   git checkout phase1-rust-wasm-core
   git status --short   # expect only untracked `spike/` (never stage `spike/`)
   git log -n 8 --oneline
   ```
2. **Finish PR A (~15 min):**
   - Generate the PR A whole-branch diff package (`git diff $(git merge-base origin/main HEAD)..HEAD`, excluding `.wasm`, `crates/vendor/pdf-inspector/external/**`, and `Cargo.lock` from inline diff while keeping `--stat`) and run one **PR A Whole-Branch Reviewer** (`research` subagent) triaging the deferred Minors above + checking full spec alignment.
   - If the reviewer asks for fixes (e.g., negative `page_h` clamp guard), fix via a subagent, run one scoped re-review, and re-run `cargo test --manifest-path crates/redline-pdf-core/Cargo.toml && npm run build:pdf-wasm && npm run typecheck && npm test && npm run build`.
   - Update this file, commit & push `phase1-rust-wasm-core`, and run `gh pr create --base main --head phase1-rust-wasm-core` with a plain-English summary (including the `< 25 MiB` `.wasm` check, test counts, and before/after benchmark numbers). **Wait for owner approval before merging PR A.**
3. **Continue to PR B (`phase1-client-ocr`: Tasks 4–5) after owner approves/merges PR A:**
   - Branch cleanly from updated `main`: `git fetch origin main && git checkout -b phase1-client-ocr origin/main`
   - Follow [`docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md) using `superpowers:subagent-driven-development`.
   - Use local cached Apache-2.0 `PP-OCRv6 Small` files in `tests/fixtures/private/phase1-spike/models/` via `REDLINE_OCR_MODELS_DIR=tests/fixtures/private/phase1-spike/models` (SHA-256 hashes verified: `pp-ocrv6_small_det.onnx` `d73e0058b7a8086bbd57f3d10b8bcd4ff95363f67e06e2762b5e814fe9c9410e`, `pp-ocrv6_small_rec.onnx` `5435fd747c9e0efe15a96d0b378d5bd157e9492ed8fd80edf08f30d02fa24634`, `ppocrv6_dict.txt` `b5f2bfe2bdd9448429e3e82b51c789775d9b42f2403d082b00662eb77e401c5d`) and remember ONLY `ort-wasm-simd-threaded.wasm` (`14,848,852` B) may be copied into `public/ocr-wasm/` (forbid `jsep.wasm` & `asyncify.wasm` so every `dist/` file stays strictly `< 25 MiB`).
4. **Proceed sequentially through PR C (Tasks 6–8) and PR D (Tasks 9–12)**, updating this file on every completed task and waiting for owner approval before merging each PR.
