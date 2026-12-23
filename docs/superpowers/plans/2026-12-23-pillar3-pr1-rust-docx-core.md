# Pillar 3 PR 1 Implementation Plan (`crates/redline-docx-core`)

> **For agentic workers:** Executed inline per approved plan on branch `pillar3/rust-docx-core`.

**Goal:** Build the standalone MIT-licensed Rust/WASM Word-to-Word comparison engine (`crates/redline-docx-core`) and shadow-mode benchmark vs `docxodus` without altering the live site, Checker, PDF crate, or CI workflows.

**Tech Stack:** Rust 1.100, `quick-xml`, `zip` (deflate), `similar`, `serde`, `serde_json`, `wasm-bindgen = 0.2.130`, Vitest, `tsx`, Open XML SDK validator.

**Spec:** `docs/superpowers/specs/2026-12-23-pillar3-rust-docx-core-design.md`

## Checklist
- [x] Branch `pillar3/rust-docx-core` created from `main`
- [x] WASM target (`wasm32-unknown-unknown`) & `wasm-bindgen` 0.2.130 installed
- [x] Scaffold `crates/redline-docx-core/Cargo.toml`
- [x] TDD `src/xml_tree.rs` & `src/package.rs`
- [x] TDD `src/accept.rs`
- [x] TDD `src/styles.rs` & `src/numbering.rs`
- [x] TDD `src/diff/{ids,tokenize,inline,blocks,table,stories,mod}.rs`
- [x] `src/lib.rs` + `scripts/build-docx-wasm.mjs` + `package.json` script
- [x] `tests/unit/docx-core-wasm.test.ts`
- [x] `scripts/benchmark-rust-vs-docxodus.ts` + Owner Word Check samples
- [x] Full verification (`cargo test`, `clippy`, `build:docx-wasm`, `typecheck`, `npm test`, `test:schema`, benchmark, `npm run build`, `oxlint`)
- [x] Independent review subagent + critical fixes applied and re-verified
- [x] Update `PLAN.md`, commit, push, and open PR 1 with Astra handoff
