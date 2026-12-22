# Pillar 2 — PR 1 of 2: Add-In Foundation, Microsoft Word Add-In & Full Viewer Dialog

> **Status:** In progress on branch `pillar2/word-addin`.
> **Base:** `origin/main` at commit `7ec129d` (after Phase 0 PRs #48–#51, Phase 1 PDF+OCR PRs #52–#55, CI PRs #58/#60, and Pillar 1 PRs #61–#63).
> **Consolidation decision (owner-approved, 2026-12-22):** Pillar 2 is consolidated from 4 PRs into **2 PRs**:
> - **PR 1 (this spec):** Foundation + Microsoft Word Add-In + Full Viewer Dialog + `word-manifest.xml` + `npm run test:manifests` (combines original 2A + 2B).
> - **PR 2 (next PR, after PR 1 approval):** Microsoft Outlook Add-In + Sideloading Docs + Real-Office Owner Checklist (combines original 2C + 2D).

## 1. Plain-English Overview

Modern Microsoft Word Add-ins are web apps hosted inside a built-in side panel. This PR reuses 100% of Redline's existing browser engine (Word↔Word, PDF↔PDF, Word↔PDF, Independent Checker, Legal Insights, Issues List, and Metadata Scrubber) from `https://useredline.dev/addin/` at **\$0 added server cost**, with **zero generative AI / LLM APIs**, **zero logging**, and **zero document persistence**.

### What lawyers get in Microsoft Word
1. **Home Ribbon → "Redline"** opens a compact 320px Task Pane.
2. **Auto-reads the active Word document** into the **Modified** slot (with a **Refresh from Word** button and a **Swap** button).
3. **Compare against any earlier `.docx` or counterparty `.pdf`** using the exact same fail-closed Checker pipeline as the main web app.
4. **Compact Tabs:** **Summary** (counts, Open Redline Viewer, Open in Word, exports), **Checks** (full independent Checker report + `.txt` download), and **Insights** (Figures & Dates, Defined-Term Ripples, Cross-References, copy digest).
5. **Full-Width Viewer Dialog (`85% × 85%`):** Clicking **Open Redline Viewer** opens `/addin/dialog#session=<uuid>` showing the full Litera-style `redline-view.ts` viewer (or `pdf-flowing-view.ts` + optional `OriginalPagesView` for scanned PDFs), clickable **Insights** drawer with jump-to-clause navigation, **Open in Word**, and Checker-gated exports.
6. **1-Click "Scrub Active Document":** Runs Pillar 1's Checker-verified Metadata Scrubber on the active Word doc (or chosen `.docx`), shows the plain-English Scrub Report + `3 / 3` Checker verdict, and offers **Open Scrubbed Copy in Word** or **Download Clean `.docx`** only when verified.

## 2. Guardrails & Hard Constraints

- **Security / CSP Isolation (`public/_headers`):**
  - Main site routes (`/`, `/app`, `/docs/*`) remain untouched with `X-Frame-Options: DENY` and zero external scripts.
  - `/addin` and `/addin/*` detach `X-Frame-Options` via `! X-Frame-Options` and enforce a strict `Content-Security-Policy: frame-ancestors` allowlisting only Microsoft Office host origins (`https://*.office.com https://*.office365.com https://*.sharepoint.com https://*.live.com https://outlook.office.com https://outlook.office365.com https://outlook.live.com https://*.teams.microsoft.com`).
  - Only `addin/index.html` and `addin/dialog.html` load `https://appsforoffice.microsoft.com/lib/1/hosted/office.js`.
  - `/api/pdf` keeps its existing same-origin security gate untouched (the add-in runs on `https://useredline.dev`).
- **Universal Classic XML Manifest (`public/addin/word-manifest.xml`):** Works across Word for Windows, Mac, and Web, with instant sideloading and M365 Admin Center deployment.
- **Office.js Safety:**
  - `readActiveWordDocument()` uses `Office.FileType.Compressed` with `4 MB` slices, falling back once to `64 KB` slices if rejected, and **always awaits `file.closeAsync()` inside a `finally` block**.
  - `openDocxInWord()` uses `Word.run(ctx => ctx.application.createDocument(base64).open())` with automatic fallback to browser download if unavailable or rejected.
  - **Chunked Base64 codec (`src/addin/base64.ts`):** Encodes in `30,720`-byte chunks (multiple of 3) and decodes in `32,768`-char chunks (multiple of 4) so 20–25 MB `.docx`/`.pdf` payloads never overflow the call stack.
  - **Zero persistence:** Task pane ↔ Dialog handoff uses in-memory Office `messageChild`/`messageParent` (or `BroadcastChannel` in standalone/mock mode) keyed by single-use URL hash `#session=<uuid>`. Internal chunk buffers are cleared immediately upon assembly and on `beforeunload`. Never touches `localStorage`, `sessionStorage`, or `indexedDB`.
- **Strict Producer/Checker Independence:** `tests/unit/independence.test.ts` forbids `src/checker/`, `src/producer/`, and `src/common/` from importing `src/addin/`. All outputs pass through existing fail-closed flows (`runComparison`, `runPdfComparison`, `runChangedPages`, `runIssuesListExport`, `runScrubDocx`).
- **Zero overlap with main app / CI / Worker:** No edits to `.github/workflows/*`, `app.html`, `index.html`, `docs.html`, `src/main.ts`, `src/app/styles/workspace.css`, `src/checker/*`, `src/producer/*`, `src/common/*`, `worker/*`, or `package-lock.json`.

## 3. Module Architecture

| File | Responsibility |
|------|----------------|
| `addin/index.html` | Task Pane HTML entry (Office.js CSP + script, dev WS token for `productionPolicy()`) |
| `addin/dialog.html` | Full-width Viewer Dialog HTML entry |
| `src/addin/base64.ts` | Chunked Base64 ↔ `Uint8Array` codec (stack-safe for multi-MB files) |
| `src/addin/office-types.ts` | Minimal TypeScript declarations for `window.Office`, `window.Word`, `window.__REDLINE_MOCK_OFFICE__` |
| `src/addin/word-host.ts` | Word adapter: `extractWordFileName`, `readActiveWordDocument`, `openDocxInWord`, `createWordHostAdapter` |
| `src/addin/office-bridge.ts` | Host detector (mock → Office.js Word → Standalone preview), `browserDownload` |
| `src/addin/dialog-channel.ts` | Ephemeral chunked payload serializer/assembler + Office/BroadcastChannel transport |
| `src/addin/taskpane.ts` | 320px Task Pane orchestration (auto-read, compare, scrub, tabs, exports, dialog host) |
| `src/addin/dialog.ts` | 85%×85% Viewer Dialog (Word/PDF viewer, Original Pages, Insights drawer jump, exports, Open in Word) |
| `src/addin/styles.css` | Dark legal styling reusing `src/app/styles/base.css` tokens (`.rl-addin-*`, `.rl-dialog-*`) |
| `public/addin/word-manifest.xml` | Classic XML Word Add-In manifest (Home tab ribbon button + PNG icon refs) |
| `public/addin/icons/icon-*.png` | 16, 32, 64, 80, 128 px PNG icons rendered from `src/app/brand/redline-app-icon-dark.svg` |
| `scripts/make-addin-icons.mjs` | Reproducible icon generator via Playwright Chromium |
| `scripts/validate-manifests.ts` | Strict XML, UUID, HTTPS, resource ID, string length, and PNG dimension validator |
| `tests/unit/addin-*.test.ts` | Unit tests for base64, word-host, dialog-channel, and manifests |
| `tests/e2e/addin.spec.ts` | `@browser-only` Playwright tests covering standalone & mock Word flows |

## 4. Handoff for Claude (UI & Visual Polish)

- **Routes:** `/addin` (`addin/index.html`, 320px-first Task Pane) and `/addin/dialog` (`addin/dialog.html`, full-width Viewer Dialog).
- **Stylesheet:** `src/addin/styles.css` (imports `src/app/styles/base.css` and matches Redline's dark palette).
- **Semantic classes ready for polish without touching logic:**
  - Task Pane: `.rl-addin-shell`, `.rl-addin-header`, `.rl-addin-badge`, `.rl-addin-wordbar`, `.rl-addin-slots`, `.rl-addin-slot`, `.rl-addin-tabs`, `.rl-addin-tabpanel`, `.rl-addin-cards`, `.rl-addin-exports`, `.rl-addin-scrub`, `.rl-addin-insights`, `.rl-addin-checks`, `.rl-addin-foot`.
  - Dialog: `.rl-dialog-shell`, `.rl-dialog-topbar`, `.rl-dialog-body`, `.rl-dialog-viewer`, `.rl-dialog-drawer`, `.rl-dialog-insight-item`, `.rl-dialog-highlight`.
- **What's left for Claude:** Visual refinement of narrow 320px spacing/typography, tab transitions, export menu affordances, Insights drawer polish, and light/dark page contrast check inside real Office panes.

## 5. Handoff for Astra (CI Pipeline Wiring & Optimization)

- **No `.github/workflows/*` files were modified in this PR.**
- **New npm scripts:**
  - `npm run test:manifests` (`tsx scripts/validate-manifests.ts`) — fast pure-Node XML + icon validation check.
  - `npm run make:addin-icons` (`node scripts/make-addin-icons.mjs`) — offline regeneration script (not needed in CI).
- **New Vite build entries:** `addin/index.html` → `dist/addin/index.html` and `addin/dialog.html` → `dist/addin/dialog.html`.
- **New Playwright E2E spec:** `tests/e2e/addin.spec.ts` (tagged `@browser-only`; intercepts `appsforoffice.microsoft.com` so no external egress is needed).
- **New unit tests:** `tests/unit/addin-base64.test.ts`, `tests/unit/addin-word-host.test.ts`, `tests/unit/addin-dialog-channel.test.ts`, `tests/unit/addin-manifests.test.ts` (picked up automatically by Vitest).
- **What's left for Astra:** Wire `npm run test:manifests` into CI if desired, verify `vitest.ci.config.ts` / `scripts/ci-impact.mjs` coverage for `src/addin/` & `addin/`, and tune E2E sharding/timing if needed for `addin.spec.ts`.
