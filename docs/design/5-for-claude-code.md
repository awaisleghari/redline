# For Claude Code: how the design was applied

This came with the design kit and is kept as a record, with its map of the files and its rules. It was applied on 22 December 2026 (Stage 10 in `PLAN.md`). The paths `code/`, `screens/` and `redline-design.patch` were in the kit, not in this repository.

## Added when it was applied

The kit's tests of the document start in the Page view, so they could not see what was missing from the other two. These were added so that nothing the old interface did was lost; `room.spec.ts` and Scenario 3 of `pdf-compare.spec.ts` guard them.

- The notes about the documents show in every view (`#notes`), not in the Page view alone.
- The room and Side by side always get the whole redline, laid out, whatever the Page view is set to.
- `linkStops()` in `pdf-viewer-state.ts` ties the change list to the marks on original PDF pages. They count differently: one change can have several marks, and a difference in a picture has a mark and no row.
- A download that fails, or comes with a remark, after Export was closed says so over the document. The Export button shows the time left.
- On a phone: zoom, the menu before a comparison, and a withheld output are all within reach.
- The browser's own zoom keys are left alone outside the Page view.
- A comparison of PDFs that fails its checks keeps its report and says so in the middle; the kit went back to the empty screen.
- Starting again clears the comparison before it, so that nothing covers the progress and Cancel.
- `.rl-main` and `.rl-app` use `overflow: clip`. With `hidden`, a browser could scroll towards the panels waiting outside the window and push the workspace aside.
- A page the room could not paint (it was not laid out at that moment) is painted when the reader is back: `paint` returns false, `resume()` tries again.

- The note “¶ break removed” is the redline's own; the panel no longer takes it for words of the clause.
- A fourth view, Insights (`insights.ts`, `legal-insights-adapter.ts`), on the engine of [pull request 61](https://github.com/awaisleghari/redline/pull/61). `insights.spec.ts` guards it.
- Export also offers an issues list (Word, spreadsheet), a summary after a full PDF, and a clean copy of the modified Word file, on the engines of pull requests [62](https://github.com/awaisleghari/redline/pull/62) and [63](https://github.com/awaisleghari/redline/pull/63). They are `OTHER_FORMATS` in `main.ts`: never remembered, never chosen for the reader. `export.spec.ts` guards them.
- **Documents keep their own fonts, sizes, colours and spacing**, in every view and every download, whichever theme the site has. The site's fonts and colours stop at the edge of the page. `compare.spec.ts` guards it.

The base is commit `f8e5780` of `awaisleghari/redline`. `code/` holds complete files under their repository paths. `redline-design.patch` is the same change as one Git patch.

## Owner questions, with the suggested answer

1. **Default light.** Suggested: dark; remembered per browser in `redline.theme`. To change it, change `public/theme.js` and `themeNow()`.
2. **Start by itself when both drafts are in.** Suggested: no, keep the button. If yes: at the end of `choose()` in `src/main.ts`, call `create()` when both are chosen and there is no refusal.
3. **Page not found.** `404.html` is built, but nothing serves it yet. `wrangler.jsonc` says `not_found_handling: "none"` and `tests/worker/worker.test.ts` expects a plain 404. Suggested: a separate change, afterwards: set `"404-page"`, check that `/api/pdf` still reaches the Worker, and update that test.

## Order of work

**Step 1. Foundations.** `tokens.css`, `base.css`, `room.css`, `theme.js`, `theme.ts`, fonts and their licences, all logo files, the browser icon. Remove the Geist and Newsreader files from `public/fonts` (not `public/fonts/standins`, which the documents use).
*Done when:* `npm run typecheck` passes and the logo and fonts load from this site.

**Step 2. Landing page, docs, page not found.** `index.html`, `landing.ts`, `landing.css`, `room.ts`, `room-paint.ts`, `sample-agreement.ts`; `docs.html`, `docs/main.ts`, `docs.css`, four articles; `404.html`, `not-found.ts`, `not-found.css`; `vite.config.ts` (one more page to build); the share picture and the script that makes it. Remove `src/app/grid.ts`.
*Done when:* `pages.spec.ts` passes.

**Step 3. Workspace.** `app.html`, `main.ts`, `everything.ts`, `changes.ts`, `side-by-side.ts`, `workspace.css`, and the look inside the sealed document root in `redline-view.ts` and `pdf-flowing-view.ts`.
*Done when:* `compare.spec.ts`, `pdf-compare.spec.ts`, `pdf-ocr-lazy.spec.ts`, `large-document.spec.ts` and the new `room.spec.ts` pass, with the converter container running.

**Step 4. Compare with the pictures, and write it down.** Take the pictures again, fix differences, copy the guides to `docs/design/`, bring README, CLAUDE.md and PLAN.md up to date.

## What each new or changed file does

| File | Role |
| --- | --- |
| `src/app/styles/tokens.css` | Every colour, size, radius and curve of the interface |
| `src/app/styles/base.css` | Fonts, buttons, rows, marks, the shell with the list on the left |
| `src/app/styles/room.css` | The room's pages, dimming, fade |
| `src/app/room.ts` | The room itself: placing, turning, coming closer. Knows nothing about documents |
| `src/app/room-paint.ts` | Paints the reader's own pages for the room from the laid-out redline |
| `src/app/changes.ts` | Reads the list of changes from the redline on the screen: kind, words, page, nearest heading, was, now |
| `src/app/everything.ts` | The workspace round the redline: room, list, filters, strip, panel, reviewing, keys, the three views |
| `src/app/side-by-side.ts` | The page of a change twice, each without the other side's marks |
| `src/app/theme.ts`, `public/theme.js` | Light and dark. The second is a plain file because the content-security policy allows no inline script |
| `src/app/landing.ts`, `sample-agreement.ts` | The walk through the room, and the invented agreement in it |
| `src/main.ts` | Same flow as before. Changes are listed below |

### What changed in `main.ts`

- The bitmap band (`grid.ts`) is gone.
- `#pair` (both file slots, the create button and the error line) moves between `#pair-idle` and `#pair-side` with the stage. The ids and the listeners are the same.
- `goTo(n)` was split out of `step(by)`. It jumps; it no longer scrolls smoothly.
- After a comparison, `everything.ready(doc, pages, stops)` hangs the pages and builds the list. `renderCounter()` tells it which change is current.
- The format menu is now a group of choices, always visible in the Export panel. `#download-more`, `openMenu` and `closeMenu` are gone. The panel is `#export-sheet`; the workspace is `inert` while it is open.
- Format names are in sentence case ("PDF, changed pages"). The rules for what is offered, and why not, are untouched.

Nothing in `src/producer`, `src/checker`, `src/common`, `worker` or `pdf-container` was changed.

### A fault found on the way, and fixed

`fit()` in `redline-view.ts` divided a page's `offsetWidth` by the zoom. Current browsers already leave the zoom out of `offsetWidth`, so whenever a page was shrunk to fit it was shrunk twice: at 1280px wide with both panels, 418px instead of 576px. It shows on the live site too, on phones and narrow windows. `naturalWidth()` handles both kinds of browser. Worth keeping even if nothing else here is.

## Tests

Updated because of where a control is or what it is called, never because of what a redline says:

| Test file | Why |
| --- | --- |
| `playwright.config.ts` | The tests of the document start in the Page view (`redline.view`) |
| `pages.spec.ts` | The landing page was tested through its two bitmap grids; now through the room. Section colours, the "soon" badge and the bitmap band are gone from the docs. New titles and font files |
| `compare.spec.ts` | Helpers `openExport` and `closeExport`; names of formats and headings; the bar legend is gone (the filters do its job); three tests that measure a page at its real size use a wider window; colours |
| `pdf-compare.spec.ts`, `large-document.spec.ts` | The same helpers |
| `tests/worker/worker.test.ts` | A font file name |
| `room.spec.ts` | New: seven tests of the room, the list, reviewing, the keys, the three views, the filters and the phone |

**What was run.** The design was first built on commit `9006d8c`. There, in a clean copy, the type check, all 925 unit tests and all 114 browser tests passed, with LibreOffice standing in for the PDF converter because there was no Docker. It was then merged onto `f8e5780`, keeping your `@browser-only` tags and the late-scroll fix. On that merged version the type check, the lint rules from `ci.yml` and the build pass. **The unit and browser tests have not been run on the merged version, and `test:pdf` and `test:worker` have not been run at all. Run them all here, with Docker.**

A small thing seen in long documents, before and after this work alike: in the 100-page test contract the cover page counts 343 changes and 342 can be stepped to. The cause was not looked for. The new "You have seen everything" message says so when the two numbers differ. Tell the owner; do not fix it as part of this.

## Rules for this and later work

- A stylesheet or a script never writes a colour. It uses a name from `tokens.css`. The exceptions are all paper: the true redline colours (`REDLINE_LOOK`, `.rl-hl-*`, the pages in `pdf-flowing-view.ts`) and the three inks for pages in the room (`PAPER_INK` in `room-paint.ts`).
- `#viewer` must stay laid out while the room is in front. The class `is-behind` hides it with `visibility`. With `display: none` the room has nothing to paint from.
- Inside the sealed document root the site's stylesheets do not apply. Names from `tokens.css` do reach it. `:host` needs `visibility: inherit` after `all: initial`.
- Only `transform` and `opacity` move, except the review bar and the radio dot.
- `#pdf-note` stays in view beside `#download`, and `.rl-foot` stays in view in the list.
- Every state of the room can be reached without it. If you add something to the room, add it to the list as well.

## Two notes left by the owner in hidden articles

Both are in articles marked `hidden: yes`, so nobody sees them yet: `privacy.html` (what is said about analytics and cookies) and `why-it-works-this-way.html` (the background). They are the owner's to write. Do not fill them in.
