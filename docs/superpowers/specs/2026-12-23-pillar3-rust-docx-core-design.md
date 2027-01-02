# Pillar 3 Design: Native Rust Word-to-Word Core (`crates/redline-docx-core`)

## Intent & Why
Replace Redline's third-party `.NET` WebAssembly black box (`docxodus` v17) with an MIT-licensed, in-house Rust Word-to-Word engine (`crates/redline-docx-core`, compiled to WebAssembly). This:
1. Breaks past `docxodus`'s accuracy ceiling (real `w:rPrChange` / `w:pPrChange` formatting rejection, word-level diffing inside text boxes, content-based table/merged-cell/nested-table alignment, clean footnote/header/footer/separator diffing).
2. Eliminates ~27 MB raw (~9.2 MB compressed) of `.NET` WASM runtime shipped to users' browsers and Word/Outlook add-ins.
3. Cuts memory usage and comparison latency on large contracts via compact Rust structures and `quick-xml` + `zip`.
4. Strengthens Producer/Checker independence: Producer (Rust + `quick-xml`) and Checker (TypeScript + `saxes`) share neither language nor XML parser.

## Goals, Non-Goals, Anti-Goals
- **Goals:** 100% pass rate on Checker (tracked + static), 100% Microsoft Open XML SDK schema validity, equal-or-better over-marking ratio vs `docxodus`, faster runtime, smaller WASM footprint, \$0 added server cost, zero generative AI.
- **Non-Goals (PR 1):** No changes to live comparison (`src/producer/produce.ts`), worker (`src/producer/compare.worker.ts`), UI (`src/app/`), independent Checker (`src/checker/`), `crates/redline-pdf-core`, or GitHub Actions CI workflows (`.github/workflows/ci.yml`).
- **Anti-Goals:** Weakening any Checker rule or test, introducing GPL/AGPL crates, or shipping any `import.meta.url` fallback in generated WASM glue.

## PR Structure (Updated 2026-12-29)
1. **PR 1 (#74, merged):** Standalone `crates/redline-docx-core` (lossless OOXML ZIP/XML reader+writer, native tracked-change acceptance, styles/numbering merge, hierarchical legal-aware diff engine, WASM build script) + side-by-side shadow-mode benchmark vs `docxodus` + Owner Word Check samples. Live site untouched.
2. **PR 2 (#75 + #76, merged):** Cutover live Word comparison to `redline-docx-core` WASM with safe `docxodus` fallback, plus stress-hardening and correctness fixes across 72 real-contract reference pairs and 1,141-pair re-tests.
3. **PR 3 (`pillar3/rust-viewer`, this PR):** Native Rust DOCX→HTML renderer in `crates/redline-docx-core` replacing `convertDocxToHtml` (keeping `docxodus`'s plain-JS `PaginationEngine`), lazy on-demand `.NET` `docxodus` loading, and independent `checkViewerPages` runtime check with non-blocking warning. See `docs/superpowers/specs/2026-12-29-pillar3-rust-viewer-design.md`.
4. **PR 4 (later):** Complete removal of `docxodus` and `public/wasm/_framework/` (~26–27 MB removed), retirement of obsolete workaround scripts, migration of Checker tests to Rust, and fixes for `versions-01641` and unsupported block types.

## Architecture (`crates/redline-docx-core`)
- `src/xml_tree.rs` — Lossless XML DOM over `quick-xml` preserving declarations, prefixes, attribute order, comments, and unknown namespaces; inherited `xml:space="preserve"` normalization; OOXML XSD child-order insertion helpers for `w:pPr`, `w:rPr`, `w:trPr`, `w:sectPr`.
- `src/package.rs` — Pure-Rust OPC `.docx` ZIP package (`zip` with `deflate` only), case-insensitive part lookup, `[Content_Types].xml` management, `.rels` management, collision-free `rIdN` allocation, subtree resource import.
- `src/accept.rs` — Single-pass native pre-existing tracked-change acceptance (Transitional & Strict namespaces, deleted rows/cells, right-to-left paragraph-mark joins, unwrap `w:ins`/`w:moveTo`, drop `w:del`/`w:moveFrom` and change records/markers).
- `src/styles.rs` — Effective character & paragraph formatting resolution (`docDefaults` → `pStyle` chain → `rStyle` chain → direct `rPr`), explicit override materialization for style collisions, `w:rPrChange`/`w:pPrChange` emission.
- `src/numbering.rs` — Canonical list signature comparison and collision-free `abstractNum`/`num` merging for cross-document `numId` collisions (remapping deleted original paragraphs only).
- `src/diff/`:
  - `ids.rs`: monotonic per-part `w:id` allocator, UTC `w:date`, author labels (`Redline (inserted|deleted|moved|formatting)`).
  - `tokenize.rs`: legal-aware inline tokenizer (currency/numbers/percentages, words, punctuation, whitespace, atomic fields, hyperlinks, inline drawings/notes).
  - `inline.rs`: `similar` Myers diff, anti-confetti smoothing, hyperlink diffing, `w:rPrChange`, text-box internal diffing (syncing `mc:Choice` and `mc:Fallback`), comment anchor preservation.
  - `blocks.rs`: block alignment, content-control row unwrapping, native move detection (`w:moveFrom`/`w:moveTo` + paired range markers), paragraph split/join detection, `w:pPrChange`.
  - `table.rs`: content-based row alignment, recursive cell diff (nested tables), `gridSpan`/`vMerge` compatibility handling.
  - `stories.rs` & `mod.rs`: multi-story orchestrator (body, section-inherited headers/footers, footnotes/endnotes + separators, comments, identical-document fast path).
- `src/lib.rs` — Rust + `#[wasm_bindgen]` API: `compare_docx`, `accept_tracked_changes`, `has_tracked_changes`, `roundtrip_docx`.
- `scripts/build-docx-wasm.mjs` — Locked release WASM build producing `src/producer/docx-wasm/` and `public/docx-wasm/`.
- `scripts/benchmark-rust-vs-docxodus.ts` — Shadow-mode benchmark comparing `docxodus` vs `redline-docx-core` on unit pairs, real-world regressions, 100-page contract, optional real-contract corpus, Open XML SDK schema validation, WASM size, speed, and RSS.

## Cross-Agent Handoffs
- **Astra (CI):** Do not edit `.github/workflows/ci.yml`; include a handoff with `cargo test --locked --manifest-path crates/redline-docx-core/Cargo.toml`, `npm run build:docx-wasm`, and caching recommendations.
- **Claude (UI):** Zero UI changes in PR 1.
