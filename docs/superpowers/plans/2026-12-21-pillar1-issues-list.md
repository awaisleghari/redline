# Pillar 1 — PR 2 of 3: Issues List Export & Independent Checker Gate Plan

> **Goal:** Implement clause-grouped Issues List generation (`.docx` landscape Word table & `.csv` spreadsheet), optional off-by-default PDF summary appendix, independent fail-closed Checker verification (`issues-list-structure` + `issues-list-fidelity`), worker/client wiring, and Open XML SDK schema validation.

**Spec:** [2026-12-21-pillar1-issues-list-design.md](../specs/2026-12-21-pillar1-issues-list-design.md)

## Global Constraints
- Zero generative AI / LLM APIs; `$0` added server compute; zero new npm dependencies.
- Strict Producer/Checker independence (`tests/unit/independence.test.ts`).
- Do NOT touch `app.html`, `src/app/styles/workspace.css`, `src/main.ts`, `src/app/flow.ts`, `src/common/*`, or `.github/workflows/*`.
- Branch: `pillar1/issues-list-export` (do NOT merge without owner approval).

## Tasks
- [x] Task 1: Branch setup, design & Claude UI handoff spec, plan doc
- [ ] Task 2: Producer `issues-list.ts`, `issues-list-docx.ts`, `issues-list-csv.ts`, `pdf-appendix.ts` (TDD)
- [ ] Task 3: Independent Checker `src/checker/issues-list-check.ts`, worker/client wiring, and `src/app/issues-list-flow.ts` (TDD)
- [ ] Task 4: Open XML SDK schema check (`scripts/schema-check.ts`), `PLAN.md`, full verification suite
- [ ] Task 5: Independent code review subagent + fix Critical/Important findings via TDD
- [ ] Task 6: Push branch & open PR 2 (do not merge)
