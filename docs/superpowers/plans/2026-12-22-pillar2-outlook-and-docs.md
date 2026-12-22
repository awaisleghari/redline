# Pillar 2 — PR 2 Implementation Plan: Outlook Add-In & Sideloading Docs

> **Spec:** `docs/superpowers/specs/2026-12-22-pillar2-outlook-and-docs-design.md`
> **Branch:** `pillar2/outlook-and-docs`

## Checklist

- [x] Sync PR #64 (`pillar2/word-addin`) with merged PR #65 (`origin/main`), refresh icons/fonts, verify & push.
- [x] Create branch `pillar2/outlook-and-docs` and write spec + plan docs.
- [x] Extend `src/addin/office-types.ts`, implement `src/addin/outlook-host.ts` and wire `src/addin/office-bridge.ts` with TDD tests (`tests/unit/addin-outlook-host.test.ts`).
- [x] Create `public/addin/outlook-manifest.xml` and expand `scripts/validate-manifests.ts` + `tests/unit/addin-manifests.test.ts` (TDD).
- [x] Add Outlook Read/Compose UI to `addin/index.html`, `src/addin/taskpane.ts`, and `src/addin/styles.css`.
- [x] Add `src/app/docs/articles/word-and-outlook.html`, update `tests/e2e/pages.spec.ts`, and add 3 Outlook E2E tests to `tests/e2e/addin.spec.ts`.
- [x] Run full verification (`oxlint`, `typecheck`, `build`, `test:manifests`, `test`, Playwright E2E), dispatch independent code review, fix any real issues, commit, push, and open PR 2.
