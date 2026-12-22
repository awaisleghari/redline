# Pillar 2 — PR 1 Implementation Plan: Foundation, Word Add-In & Full Viewer Dialog

> **Spec:** `docs/superpowers/specs/2026-12-22-pillar2-word-addin-design.md`
> **Branch:** `pillar2/word-addin`

## Checklist

- [x] Create branch `pillar2/word-addin` and write spec + plan docs.
- [x] Configure `public/_headers` (detach `X-Frame-Options` and set Office-only `frame-ancestors` on `/addin` & `/addin/*`), `vite.config.ts` routing/entries, `scripts/live-check.ts`, `tests/unit/deploy-config.test.ts`, and `tests/unit/independence.test.ts` (TDD).
- [x] Implement `src/addin/base64.ts`, `src/addin/office-types.ts`, `src/addin/word-host.ts`, `src/addin/office-bridge.ts` with unit tests (TDD).
- [x] Implement `src/addin/dialog-channel.ts` with unit tests (TDD).
- [x] Generate PNG icons (`scripts/make-addin-icons.mjs`), create `public/addin/word-manifest.xml`, implement `scripts/validate-manifests.ts`, wire `npm run test:manifests`, and add `tests/unit/addin-manifests.test.ts` (TDD).
- [x] Build `addin/index.html`, `addin/dialog.html`, `src/addin/styles.css`, `src/addin/taskpane.ts`, and `src/addin/dialog.ts`.
- [x] Add Playwright E2E spec `tests/e2e/addin.spec.ts` (`@browser-only`).
- [x] Run full verification (`build`, `test:manifests`, `typecheck`, `test`, Playwright E2E), dispatch independent review subagent, fix all 6 real findings, commit, push, and open PR 1.
