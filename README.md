# Redline

An open-source web app that compares two Word documents (an original and a
modified version) and produces a legal-style redline, in the manner of Litera
Compare. Comparison happens in your browser: the documents are not uploaded
anywhere to be compared. No AI model is used anywhere in the product.

The project is under construction. `PLAN.md` holds the design, the stages of
work and a running status log.

## Running it locally

You need [Node.js](https://nodejs.org) 22 or later.

```bash
npm install
```

```bash
npm run dev
```

Then open the address it prints (normally http://localhost:5173). The site has
three screens: the landing page (`/`), the workspace (`/app`) and the docs
(`/docs`). In the workspace, add an original and a modified `.docx` and press
create redline. The workspace opens on every page of the redline at once, with
the pages that changed lit, a list of the changes, and what each one was and is
now. The Page view shows the redline as it downloads; Side by side shows one
page before and after. Insights lists the figures, defined terms and
cross-references the changes touch, found by fixed rules in the browser. The Export panel holds the checks and four downloads: a PDF, a PDF of the changed
pages only, a Word file with the static (Litera-style) redline, and a Word file
with tracked changes. Each is offered only if every check on it passed.

The viewer shows the redline as the pages of the document itself, in its own
fonts and layout, laid out in the browser; a switch shows only the pages that
hold a change. The PDF of the changed pages is cut from the PDF in the browser
(`src/producer/changed-pages.ts`) and checked by the Checker
(`src/checker/changed-pages.ts`) before it is offered. A change in a running
header or footer keeps the first page it appears on, not every page.

The docs articles are plain files, one per article, in
`src/app/docs/articles/` (see the README there). The design the screens are
built to is in `docs/design/`: open `docs/design/palette.html` to see every
colour and component working. Anything new follows
`docs/design/3-styling-anything-new.md`.

The Word-to-Word comparison engine and DOCX-to-HTML viewer renderer are written
in Rust (`crates/redline-docx-core`) and compiled to WebAssembly
(`public/docx-wasm/`). [docxodus](https://www.npmjs.com/package/docxodus)
provides the plain-JavaScript `PaginationEngine` for page layout; its .NET
runtime (`public/wasm/`) is loaded lazily only as a fallback if the Rust
comparison or viewer renderer fails or is refused by the Checker.
`npm run dev` and `npm run build` stage both runtimes automatically.

## Tests

```bash
npm test
```

runs the unit tests (Vitest). These include the Checker's tests: every
generated document pair must pass it, and every deliberately broken output in
`tests/fixtures/broken.ts` must be caught.

```bash
npm run test:schema
```

validates every generated output against the Office Open XML schema with
Microsoft's Open XML SDK. It needs the .NET 10 SDK
(`apt-get install -y dotnet-sdk-10.0` on Ubuntu).

```bash
npm run test:e2e
```

runs the browser tests (Playwright, in Chromium). The first time, install the
browser with `npx playwright install chromium`.

```bash
npm run test:pdf
```

builds and runs the PDF converter container and checks its output. It needs
Docker. So do the browser tests, because they include making a PDF.

```bash
npm run test:worker
```

runs the real Cloudflare Worker locally (`wrangler dev`, with the converter
container behind it) and tests the site as it is deployed: the page, the PDF
route, and that the converter holds nothing afterwards. It needs Docker.

```bash
npm run test:all
```

runs the type check and all five.

## The PDF converter

Making the PDF is the one step that happens on a server. `pdf-container/` holds
a small image (Ubuntu, OnlyOffice's converter `x2t`, and open fonts) that turns a
static redline into a PDF and keeps nothing. To use it locally:

```bash
npm run build:pdf-image
```

```bash
docker run --rm -p 127.0.0.1:8791:8080 redline-pdf
```

With that running, `npm run dev` can make PDFs. `worker/` holds the Cloudflare
Worker that does the same job in production.

## How to deploy

The site runs on Cloudflare. It needs the Workers Paid plan, because the PDF
converter is a Cloudflare Container. `wrangler.jsonc` holds the deployment
settings, apart from the handful in the Cloudflare dashboard listed below, and
the repository holds no password, token or key.

What gets set up on Cloudflare:

- **A Worker called `redline`**, at `https://useredline.dev` and
  `https://www.useredline.dev` (both "custom domains", set in `wrangler.jsonc`;
  the domain must be in the same Cloudflare account, with no other DNS record
  on either name). The `workers.dev` address is switched off.
  Cloudflare serves the built site (`dist/`) directly. The Worker's own code
  (`worker/`) answers two addresses only: `/api/pdf` (the PDF step) and
  `/api/converter-state` (below).
- **The PDF converter**: the image in `pdf-container/`, one copy at most. It
  starts when a PDF is asked for and is shut down after one idle minute,
  which also discards its disk. It has no access to the internet.
- **No storage of any kind** (no database, no file store) and **no logs**:
  Cloudflare's request logs are switched off for the Worker and the converter.
  `tests/unit/deploy-config.test.ts` fails if any of that changes.

### Automatic deployment (how the live site is run)

The GitHub repository is connected to Cloudflare ("Workers Builds"). Whenever
`main` changes, Cloudflare builds the site and the converter image and deploys
them. To set that up once, in the Cloudflare dashboard: **Workers & Pages**,
**Create application**, choose **GitHub**, pick this repository, and set:

| Setting | Value |
|---|---|
| Project name | `redline` (must match `name` in `wrangler.jsonc`) |
| Production branch | `main` |
| Build command | `npm test && npm run build` (the unit and Checker tests must pass before anything is published) |
| Deploy command | `npx wrangler deploy` |
| Preview builds for other branches | off |
| Protect with Cloudflare Access | off (the site is public; switching it on puts a login in front of the whole site) |

Those six settings live in the Cloudflare dashboard, not in this repository.
Merging to `main` is what publishes, so `main` should only ever receive work
whose full test suite (`npm run test:all`) has passed.

Things to know:

- **A deployment is not all-or-nothing.** Cloudflare publishes the new site
  first and then builds and rolls out the converter image. If the image build
  fails, the site is live with the previous converter (or, the very first
  time, none: "Make PDF" then reports that the converter could not be reached).
  Use **Retry build** in the dashboard.
- **The first deployment needs a few minutes** after it finishes before the
  converter answers.
- **What Cloudflare itself adds.** Cloudflare may attach
  its own network-error reporting headers (`report-to`, `nel`) to every reply,
  so a visitor's browser may tell Cloudflare when a request to the site fails
  (the address, the time, the visitor's IP address; never a document). It also
  serves its own `/robots.txt`, and keeps its own counts and timings of
  requests. None of this can be switched off from this repository.
- **Set a billing alert.** Cloudflare has no spending cap. In the dashboard:
  **Manage Account**, **Billing**, **Billable usage**, **Create budget alert**.

### Deploying by hand

With Docker running and a Cloudflare login (`npx wrangler login`):

```bash
npm run deploy
```

### Checking the live site

```bash
npm run build
```

```bash
npm run test:live -- https://useredline.dev
```

makes real PDFs through the live converter, runs the Checker on each, and
confirms the refusals and the security headers. It needs `curl`; behind a
proxy, set `NODE_USE_ENV_PROXY=1`.

```bash
REDLINE_URL=https://useredline.dev npm run test:e2e
```

runs the whole browser suite against the live site (Docker is still needed
locally: a few tests make deliberately wrong PDFs to prove they are withheld).

`/api/converter-state` is a public, read-only report on the converter: either
`asleep` or three counts (conversions attempted since it
started, files it holds that were not there when it started (a file changed
since then, or a block of shared memory, counts too), OnlyOffice converter
processes running). Between conversions the last two must be 0. It never
reports a name, a size or any content, and asking never starts the converter
or keeps it awake. `/api/converter-state?detail` adds where any counted
files are, as a count per system folder.

## How it is built

The product has two halves that do not share code (a test enforces this):

- `src/producer/` makes the outputs (the compare engine, in a Web Worker).
- `src/checker/` is an independent reviewer. It re-reads the two uploads and
  each output from their raw bytes, in its own Web Worker, and decides whether
  the output may be released. `src/app/flow.ts` is the only route by which an
  output reaches the user, and it releases one only when every check passes.

`scripts/early-checks/` holds the one-off scripts behind the engine findings
recorded in `PLAN.md` (same output as the .NET build, speed on a 100-page
contract, viewer fidelity).

## License

GNU Affero General Public License, version 3 (AGPL-3.0). See `LICENSE`.
Copyright (c) 2026 Redline contributors.

The project was MIT-licensed until 2 December 2026. It moved to the AGPL when
OnlyOffice's converter, which is under the AGPL, became the program that makes
the PDF. The source of everything the hosted site runs is this repository,
linked from the site's footer.

Programs and fonts the PDF converter's image contains, which are not part of
this repository's own code:

- OnlyOffice's converter (`x2t`) and layout scripts, AGPL-3.0, unmodified, taken
  from the `onlyoffice/documentserver` image. Source:
  <https://github.com/ONLYOFFICE/core> and <https://github.com/ONLYOFFICE/sdkjs>.
- Fonts: Liberation, Carlito, Caladea and DejaVu from Ubuntu's packages, the
  fonts OnlyOffice ships, and Gelasio (SIL Open Font License; the licence is in
  `pdf-container/fonts/gelasio/OFL.txt`).

The site's own typefaces (`public/fonts/`): Mona Sans and Source Serif 4, as
packaged for the web by Fontsource (Latin characters), under the SIL Open Font
License; the licences are beside them.

Fonts the site itself serves to the viewer, for documents whose fonts the
reader's computer lacks (`public/fonts/standins/`): Liberation Sans, Serif and
Mono, Carlito, Caladea and Gelasio, unmodified, as WOFF2 files, under the SIL
Open Font License (`public/fonts/standins/OFL.txt`, with each font's copyright
notice).

Libraries of note: `crates/redline-docx-core` (MIT; Rust Word comparison engine
and DOCX-to-HTML viewer renderer, compiled to WebAssembly), `docxodus` (MIT;
plain-JavaScript `PaginationEngine` and lazy-loaded .NET fallback), `pdf-lib`
(MIT; cuts the changed-pages PDF) and PDF.js (Apache-2.0; the Checker's reading
of PDFs). The Checker also includes an independent viewer completeness check
(`src/checker/viewer-check.ts`).
