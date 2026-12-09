# Phase 1 Implementation Resume State

> **Purpose:** Single source of truth so any fresh agent or refreshed session can resume Phase 1 (Stage 2C) immediately without redoing completed work or re-reading truncated chat history.

- **Approved Design Spec:** [`docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md) (`docs/phase1-pdf-compare-design` @ `9eec571`)
- **Stage 2C Implementation Plan:** [`docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md`](file:///home/antigravity/awaisleghari/redline/docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md) (`docs/phase1-pdf-compare-design` @ `56907a7`)
- **Stage 2A Spike Reference:** Branch `spike/phase1-pdf-compare` (`2d197fa`) — [`spike/BENCHMARK_REPORT.md`](file:///home/antigravity/awaisleghari/redline/spike/BENCHMARK_REPORT.md) & [`spike/pdf-inspector-cid-space-fix.patch`](file:///home/antigravity/awaisleghari/redline/spike/pdf-inspector-cid-space-fix.patch)
- **Active Branch:** `phase1-rust-wasm-core`
- **Last Verified Commit:** `efcf2c5` (Task 2 complete & review clean; base `807561c`)
- **Next Exact Step:** Execute **Task 3** of PR A (`src/producer/docx-to-ir.ts`, `pdf-protocol.ts`, `pdf-compare.worker.ts`, `pdf-compare-client.ts`, `tests/unit/docx-to-ir.test.ts` + PR A verification/review gate)

---

## PR Status Overview

| PR | Branch | Tasks | Status | PR URL | Notes |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **PR A** | `phase1-rust-wasm-core` | Tasks 1–3 | **In Progress (Tasks 1–2/3 complete)** | _TBD_ | `pdf_compare_wasm_bg.wasm` = `6,366,053` B (`6.07 MiB`) |
| **PR B** | `phase1-client-ocr` | Tasks 4–5 | Pending PR A merge | _TBD_ | Offline ORT WASM + `PP-OCRv6 Small` lazy Cache API worker |
| **PR C** | `phase1-checker-and-exporters` | Tasks 6–8 | Pending PR B merge | _TBD_ | Local exporters + Independent Checker + `flow.ts` gating |
| **PR D** | `phase1-workspace-ui` | Tasks 9–12 | Pending PR C merge | _TBD_ | Visual Pixel Diff + Dual Viewer + Docs + Playwright E2E |

---

## Task Checklist (PR A)

- [x] **Task 1:** DOM-Free Rust WASM Core Crate & Patched `pdf-inspector` (`17a880f`, `b8a37fa`; `cargo test` 2 lib + 9 probe, `build:pdf-wasm` `5.88 MiB`, `typecheck`, `independence.test.ts` 25/25)
- [x] **Task 2:** Structural Reflow Reconstruction, Move Detection & `page_map` (`efcf2c5`; `cargo test` 22/22 0 warnings, `build:pdf-wasm` `6.07 MiB`, `vitest` `pdf-core-wasm` 3/3 + `independence` 25/25, `typecheck` clean)
- [ ] **Task 3:** Producer DOCX → IR Extractor, PDF Compare Worker & PR A Gate

---

## Exact Pickup Instructions (If Resuming Mid-Stream)

1. Read this file (`PHASE1_RESUME_STATE.md`), `docs/superpowers/plans/2026-12-08-phase1-pdf-compare.md`, and `docs/superpowers/specs/2026-12-08-phase1-pdf-compare-design.md`.
2. Check `git log -n 10 --oneline` and `git status --short` (do **not** stage untracked `spike/` or git-ignored `tests/fixtures/private/`).
3. Continue cleanly from the first `[ ]` task above using **`superpowers:subagent-driven-development`**:
   - **Critical rule for `src/producer/pdf-wasm/pdf_compare_wasm.js`:** Strip any `new URL('pdf_compare_wasm_bg.wasm', import.meta.url)` specifier so `tests/unit/independence.test.ts` never flags it as a disallowed package import; callers pass `/pdf-wasm/pdf_compare_wasm_bg.wasm` explicitly.
   - **Critical local cache paths for PR B (`PP-OCRv6 Small`):** Pre-downloaded Apache-2.0 `PP-OCRv6 Small` files exist in git-ignored `tests/fixtures/private/phase1-spike/models/` with verified SHA-256 hashes:
     - `pp-ocrv6_small_det.onnx` (`9,880,512` B): `d73e0058b7a8086bbd57f3d10b8bcd4ff95363f67e06e2762b5e814fe9c9410e`
     - `pp-ocrv6_small_rec.onnx` (`21,159,378` B): `5435fd747c9e0efe15a96d0b378d5bd157e9492ed8fd80edf08f30d02fa24634`
     - `ppocrv6_dict.txt` (`74,947` B): `b5f2bfe2bdd9448429e3e82b51c789775d9b42f2403d082b00662eb77e401c5d`
   - Never merge any PR into `main` without owner approval.
