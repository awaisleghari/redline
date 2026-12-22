# Pillar 2 — PR 2 of 2: Microsoft Outlook Add-In & Sideloading Docs

> **Status:** In progress on branch `pillar2/outlook-and-docs`.
> **Base:** `pillar2/word-addin` (synced with `origin/main` after PR #65).
> **Consolidation:** Combines original Pillar 2 PR 2C (Outlook Add-In) and PR 2D (Documentation, Sideloading Guide & Real-Office Owner Check).

## 1. Plain-English Overview

Lawyers receive most contract turns as email attachments. This PR brings Redline directly inside **Microsoft Outlook** (both **Reading** incoming emails and **Composing** replies) plus a plain-English setup guide at `/docs/word-and-outlook` for Mac, Windows, Web, and Microsoft 365 Admin Center.

- **Read Mode:** Auto-detects every `.docx` and `.pdf` attachment on the email:
  - **2 supported attachments:** 1-click **"Compare these 2 attachments"** button loads both and runs the comparison immediately (users can still swap Original/Modified).
  - **1 supported attachment:** Auto-loads it into **Modified** and prompts to drop/pick the earlier **Original** draft.
  - **3+ supported attachments:** Lists each attachment with quick **Original** / **Modified** assignment buttons.
  - **Cloud-link attachments (OneDrive/SharePoint):** Clearly flagged with a plain-English instruction to download the file first and drop it in.
  - **Inline images / unsupported / legacy `.doc` / >25 MB files:** Classified clearly and never crash the pane.
- **Compose Mode (Reply / New Email):** Adds **"Attach to Email"** actions for Checker-passed outputs only:
  - Static Redline (`.docx`)
  - Tracked Changes (`.docx`, Word↔Word)
  - Flowing/Full PDF (`.pdf`)
  - Issues List (`.docx` / `.csv`)
  - Scrubbed Clean Copy (`.docx`, Metadata Scrubber)
  - Enforces an **18 MB raw limit** (`~24 MB` Base64) safely under Outlook's 25 MB attachment ceiling with a clear fallback suggesting Download.
- **Zero AI, \$0 added server cost, zero logging, zero document persistence**, strict Producer/Checker independence.

## 2. Manifest & Docs

- **`public/addin/outlook-manifest.xml`:** Classic XML `MailApp` manifest (`Id: 4f29c810-7b64-4d8e-a132-9c5e3a71f402`), `Mailbox` host (`MinVersion="1.8"`), `ReadWriteItem` permissions, both `MessageReadCommandSurface` and `MessageComposeCommandSurface`, icons `icon-64.png` / `icon-128.png` (top-level) and `icon-16/32/80.png` (ribbon).
- **`scripts/validate-manifests.ts`:** Validates Outlook-specific rules (`MailApp`, `Mailbox`, `ReadWriteItem`, both Read and Compose command surfaces, 64/128 icon sizes) and unique `<Id>` UUIDs across all manifests.
- **`src/app/docs/articles/word-and-outlook.html`:** Plain-English 2-minute sideloading guide with direct downloads for `/addin/word-manifest.xml` and `/addin/outlook-manifest.xml`, covering Web, Mac, Windows, and M365 Admin Center.

## 3. Real-Office Owner Verification Checklist

1. **Word sideload:** Sideload `word-manifest.xml` → verify Home ribbon **Redline** button opens Task Pane → active doc auto-loads → compare against a second `.docx`/`.pdf` → open full Viewer Dialog → jump an Insight → **Open in Word** opens the redline cleanly → **Scrub Active Document** passes `3 / 3` and opens clean copy.
2. **Outlook Read mode:** Sideload `outlook-manifest.xml` → open an email with 2 `.docx` attachments → click **Compare these 2 attachments** → verify full Viewer Dialog opens → test an email with 1 attachment (auto-fills Modified) and a OneDrive cloud link (plain-English notice shown).
3. **Outlook Compose mode:** Reply to an email → open Redline → compare → click **Attach Static Redline (.docx) to Email** and **Attach Issues List (.csv) to Email** → confirm both attachments appear on the outgoing draft.

## 4. Handoff for Claude (UI & Visual Polish)

- **New surfaces:**
  - Outlook attachments bar (`#outlook-bar`, `.rl-addin-outlookbar`, `.rl-addin-att-list`, `.rl-addin-att-item`, `.rl-addin-att-actions`, `.rl-addin-att-warn`) in `addin/index.html` / `src/addin/styles.css`.
  - Compose-mode attach buttons (`#outlook-attach-actions`, `#scrub-attach-email`, `#outlook-attach-status`) in `addin/index.html`.
  - Docs article at `/docs/word-and-outlook` (`src/app/docs/articles/word-and-outlook.html`).
- **What's left for Claude:** Polish Outlook attachment cards, cloud-link warning badges, and align `/addin` & `/addin/dialog` visual language with PR #65's Mona Sans redesign tokens (`src/app/styles/tokens.css`).

## 5. Handoff for Astra (CI Pipeline Wiring & Optimization)

- **No `.github/workflows/*` files were modified.**
- **Updated checks:**
  - `npm run test:manifests` now validates **both** `word-manifest.xml` and `outlook-manifest.xml` plus cross-manifest unique UUIDs.
  - `tests/e2e/addin.spec.ts` adds 3 `@browser-only` Outlook Read/Compose tests.
  - `tests/e2e/pages.spec.ts` adds `/docs/word-and-outlook` and verifies both manifest XML files return HTTP 200.
