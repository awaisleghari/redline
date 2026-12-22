# Pillar 1 — PR 3 of 3: Checker-Verified Metadata & Hidden-Data Scrubber Plan

> **Goal:** Implement an in-browser `.docx` metadata & hidden-data scrubber (`scrubDocx`), worker/client wiring, an independent fail-closed Checker gate (`scrub-content-intact`, `scrub-metadata-clean`, `scrub-structure`), Open XML SDK schema validation, and Claude UI handoff.

**Spec:** [2026-12-22-pillar1-metadata-scrubber-design.md](../specs/2026-12-22-pillar1-metadata-scrubber-design.md)

## Global Constraints
- Zero generative AI / LLM APIs; `$0` added server compute; zero new npm dependencies.
- Strict Producer/Checker independence (`tests/unit/independence.test.ts`).
- Do NOT touch `app.html`, `src/app/styles/workspace.css`, `src/main.ts`, `src/app/flow.ts`, `src/common/*`, `.github/workflows/*`, `package.json`, or `package-lock.json`.
- Branch: `pillar1/metadata-scrubber` (do NOT merge without owner approval).

## Tasks
- [x] Task 1: Branch setup, design & Claude UI handoff spec, plan doc
- [x] Task 2: Producer `src/producer/scrub-docx.ts` + worker/client wiring (TDD)
- [x] Task 3: Independent Checker `src/checker/scrub-check.ts` + worker/client wiring + `src/app/scrub-flow.ts` (TDD)
- [x] Task 4: Open XML SDK schema check (`scripts/schema-check.ts`), `PLAN.md`, `oxlint`, and full verification suite
- [x] Task 5: Independent code review subagent + fix Critical/Important findings via TDD
- [ ] Task 6: Push branch, confirm all CI checks green, and open PR 3 (do not merge)
