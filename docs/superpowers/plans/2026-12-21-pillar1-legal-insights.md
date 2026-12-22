# Pillar 1 — PR 1: Legal Insights Engine (1A + 1B + 1C) Implementation Plan

> **Goal:** Build the consolidated, deterministic, zero-AI Legal Insights engine covering Figures & Dates Digest (1A), Defined-Term Ripple Checker (1B), and Broken Cross-Reference & Schedule Audit (1C), plus Copy Digest formatters, Word/PDF adapters, and a complete UI handoff specification for Claude.

**Spec:** [2026-12-21-pillar1-legal-insights-design.md](../specs/2026-12-21-pillar1-legal-insights-design.md)

## Global Constraints
- Zero generative AI / LLM APIs; `$0` added server compute; 100% in-browser TypeScript.
- Zero new npm dependencies.
- Strict Producer/Checker independence (`tests/unit/independence.test.ts`).
- Do NOT touch `app.html`, `src/app/styles/workspace.css`, `src/main.ts`, `src/common/*`, or `.github/workflows/*` (parallel work with Claude UI rework & Codex PR #60).
- Branch: `pillar1/legal-insights-engine` (do NOT merge without owner approval).

## Tasks
- [x] Pre-flight branch setup & baseline verification
- [ ] Task 1: Design & Claude UI handoff spec, shared `types.ts`, and `context.ts`
- [ ] Task 2: PR 1A `figures-digest.ts` (TDD: RED → GREEN)
- [ ] Task 3: PR 1B `defined-terms.ts` (TDD: RED → GREEN)
- [ ] Task 4: PR 1C `cross-refs.ts` + `docx-fields.ts` (TDD: RED → GREEN)
- [ ] Task 5: `adapters.ts`, `format-digest.ts`, `index.ts`, and `src/app/legal-insights-adapter.ts` (TDD: RED → GREEN)
- [ ] Task 6: Update `PLAN.md` status log & run `npm run typecheck && npm test && npm run build`
- [ ] Task 7: Independent code review subagent + fix Critical/Important findings via TDD
- [ ] Task 8: Push branch & open PR 1 (do not merge)
