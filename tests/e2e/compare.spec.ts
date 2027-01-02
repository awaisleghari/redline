/**
 * Browser tests of the workspace (/app): add two files, create the redline, see
 * it in the viewer, read the checks, download each format; and the refusals and
 * withheld outputs. The landing page and the docs are in pages.spec.ts.
 */
import { expect, test, type Locator, type Page } from '@playwright/test';
import { initialize } from 'docxodus/core';
import { readFile } from 'node:fs/promises';
import { checkChangedPages, checkPdfComplete, checkStaticRedline, checkTrackedChanges, CHECKS_FOR } from '../../src/checker';
import { markedPages } from '../../src/checker/changed-pages';
import { readPdf } from '../../src/checker/pdf';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { BROKEN_CASES, breakOutput, expectedFailures } from '../fixtures/broken';
import { BROKEN_STATIC_CASES, expectedStaticFailures } from '../fixtures/broken-static';
import { BROKEN_SOURCE_PAGES, buildRedlinePdf, extractOf } from '../fixtures/changed-pages';
import { convertToPdf } from '../pdf/container';
import { buildLargeContract } from '../fixtures/large';
import { ALL_PAIR_SPECS, PAIR_SPECS, buildDocx, buildPair, pairById } from '../fixtures/pairs';
import { fullExpectation, readTrackedChanges } from '../helpers/tracked-changes';

/** The formats, the download button and the checks are in the Export panel; the rest of the workspace waits while it is open. */
async function openExport(page: Page): Promise<void> {
  if (await page.locator('#export-sheet').evaluate((sheet: HTMLElement) => sheet.inert)) await page.locator('#export-open').click();
  await expect(page.locator('#export-close')).toBeInViewport({ ratio: 1 });
}
async function closeExport(page: Page): Promise<void> {
  if (!(await page.locator('#export-sheet').evaluate((sheet: HTMLElement) => sheet.inert))) await page.locator('#export-close').click();
  await expect(page.locator('#export-sheet')).toBeHidden();
}


const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

type Format = 'pdf' | 'pdf-changed' | 'static' | 'tracked';

async function chooseFiles(page: Page, original: Uint8Array | Buffer, modified: Uint8Array | Buffer, names = ['original.docx', 'modified.docx']): Promise<void> {
  await page.locator('#original').setInputFiles({ name: names[0]!, mimeType: DOCX_MIME, buffer: Buffer.from(original) });
  await expect(page.locator('#file-original')).toBeVisible();
  await page.locator('#modified').setInputFiles({ name: names[1]!, mimeType: DOCX_MIME, buffer: Buffer.from(modified) });
  await expect(page.locator('#file-modified')).toBeVisible();
}

/** Choose a format in the export menu. */
async function pickFormat(page: Page, format: Format): Promise<void> {
  await openExport(page);
  await page.locator(`#download-menu [data-format="${format}"]`).click();
  await expect(page.locator('#download')).toHaveAttribute('data-format', format);
}

/** Download a format through the export button, as a user would. */
async function download(page: Page, format: Format): Promise<{ name: string; bytes: Uint8Array }> {
  if ((await page.locator('#download').getAttribute('data-format')) !== format) await pickFormat(page, format);
  const downloadPromise = page.waitForEvent('download', { timeout: 90_000 });
  await openExport(page);
  await page.locator('#download').click();
  const file = await downloadPromise;
  await closeExport(page);
  return { name: file.suggestedFilename(), bytes: new Uint8Array(await readFile(await file.path())) };
}

async function downloadReport(page: Page): Promise<string> {
  await openExport(page);
  if ((await page.locator('#checks-toggle').getAttribute('aria-expanded')) !== 'true') await page.locator('#checks-toggle').click();
  const downloadPromise = page.waitForEvent('download');
  await page.locator('#download-report').click();
  const file = await downloadPromise;
  expect(file.suggestedFilename()).toBe('redline-check-report.txt');
  return new TextDecoder().decode(await readFile(await file.path()));
}

async function compare(page: Page, original: Uint8Array, modified: Uint8Array, expectedState = 'done'): Promise<void> {
  await page.goto('/app');
  await chooseFiles(page, original, modified);
  await closeExport(page);
  await page.getByRole('button', { name: 'create redline' }).click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', expectedState, { timeout: 60_000 });
}

/**
 * The viewer keeps the document in a sealed part of the page (a shadow root), so the document's styles and the
 * site's cannot reach each other. Playwright's locators see into it; plain page scripts must be handed the root.
 */
const shownNodes = (page: Page): Promise<number> => page.locator('#doc').evaluate((host) => host.shadowRoot?.childNodes.length ?? host.childNodes.length);
/** The pages of the redline as the viewer lays them out, in order. */
const sheets = (page: Page) => page.locator('#doc .page-box');
/** The engine's page for a document, with the given style rules and body: the shape the viewer lays out as pages. */
const pagedHtml = (styles: string, inner: string, head = ''): string =>
  `<html xmlns="http://www.w3.org/1999/xhtml"><head><style>${styles}</style>${head}</head><body><div id="pagination-staging" class="page-staging">` +
  '<div data-section-index="0" data-page-width="595.3" data-page-height="841.9" data-content-width="451.3" data-content-height="697.9" data-margin-top="72.0" data-margin-right="72.0" data-margin-bottom="72.0" data-margin-left="72.0" data-header-height="35.4" data-footer-height="35.4" data-page-num-start="0">' +
  `${inner}</div></div><div id="pagination-container" class="page-container"></div></body></html>`;

/** The page must never log an error or throw. */
function watchForErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  page.on('pageerror', (error) => errors.push(error.message));
  return errors;
}

test('the workspace opens empty, with create disabled until both files are added, and works from the keyboard', { tag: '@browser-only' }, async ({ page }) => {
  const errors = watchForErrors(page);
  await page.goto('/app');
  await expect(page.getByRole('heading', { name: 'Bring two drafts.' })).toBeVisible();
  await expect(page.locator('#viewer-title')).toHaveText('new redline');
  await expect(page.getByText('Word or PDF, up to 25 MB each')).toBeVisible();
  await expect(page.getByText('Your changes will be listed here, in the order they appear.')).toBeVisible();
  // Two empty slots of the same size.
  await expect(page.getByRole('button', { name: /Original\s*Drop the earlier draft, or choose a file/ })).toBeVisible();
  await expect(page.getByRole('button', { name: /Modified\s*Drop the later draft, or choose a file/ })).toBeVisible();
  const button = page.locator('#create');
  await expect(button).toBeDisabled();
  const pair = await buildPair(PAIR_SPECS[0]!);
  await page.locator('#original').setInputFiles({ name: 'Services Agreement v1.docx', mimeType: DOCX_MIME, buffer: Buffer.from(pair.original) });
  await expect(page.locator('#file-original')).toBeVisible();
  await expect(button).toBeDisabled();
  await page.locator('#modified').setInputFiles({ name: 'A very long name for the second version of the Services Agreement, as marked up by the other side.docx', mimeType: DOCX_MIME, buffer: Buffer.from(pair.modified) });
  await expect(button).toBeEnabled();
  // The name is shown without its extension; the full name is there on hover. Both slots stay the same size.
  await expect(page.locator('#name-original')).toHaveText('Services Agreement v1');
  await expect(page.locator('#name-original')).toHaveAttribute('title', 'Services Agreement v1.docx');
  await expect(page.locator('#file-original .rl-filemeta')).toHaveText(/^original · docx · \d+ KB$/);
  const [first, second] = [await page.locator('#file-original').boundingBox(), await page.locator('#file-modified').boundingBox()];
  expect(first!.height).toBeGreaterThanOrEqual(148);
  expect([second!.width, second!.height]).toEqual([first!.width, first!.height]);
  // The footer links to the source and says where the comparison happens.
  await expect(page.getByRole('link', { name: 'Source code' })).toHaveAttribute('href', /github\.com\/awaisleghari\/redline/);
  await expect(page.locator('.rl-foot')).toContainText('Compared in your browser. Nothing is uploaded, except to make a PDF, which is deleted at once. No AI is used.');
  // Keyboard: Ctrl+Enter (⌘+Enter on a Mac) creates the redline.
  await expect(page.locator('#create-hint')).toHaveText(/^(Ctrl|⌘) ↵$/);
  await page.keyboard.press((await page.locator('#create-hint').textContent())!.startsWith('⌘') ? 'Meta+Enter' : 'Control+Enter');
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await expect(page.getByRole('button', { name: 'create redline again' })).toBeVisible();
  await expect(page.locator('#viewer-title')).toHaveText('A very long name for the second version of the Services Agreement, as marked up by the other side');
  // The + button starts again from nothing.
  await closeExport(page);
  await page.getByRole('button', { name: 'Start a new redline' }).click();
  await expect(page.getByRole('heading', { name: 'Bring two drafts.' })).toBeVisible();
  await expect(page.locator('#pick-original')).toBeVisible();
  await expect(page.locator('#pick-modified')).toBeVisible();
  await expect(page.locator('#doc')).toBeEmpty();
  expect(errors).toEqual([]);
});

test('while the redline is created the button and the creating screen count the seconds down', { tag: '@browser-only' }, async ({ page }) => {
  const pair = await buildPair(PAIR_SPECS[0]!);
  await page.goto('/app');
  await chooseFiles(page, pair.original, pair.modified);
  // The page's clock is held, so the creating screen stays up until it is moved on.
  await page.clock.install();
  await closeExport(page);
  await page.locator('#create').click();
  await expect(page.locator('#create-label')).toHaveText('creating redline · 3s');
  await expect(page.locator('#create-countdown')).toHaveText('about 3 seconds left');
  // For the eye only: a screen reader is told once that the documents are being compared, not every second.
  await expect(page.locator('#create-countdown')).toHaveAttribute('aria-hidden', 'true');
  // (The comparison itself is not held by the page's clock, so only the first reading is certain here; counting down
  // to "almost done" is proven on the PDF's countdown, which shares the arithmetic.)
  await page.clock.runFor(2000);
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await expect(page.locator('#create-countdown')).toHaveText('');
  await expect(page.locator('#create-label')).toHaveText('create redline');
});

test('the creating screen is shown while the redline is made', { tag: '@browser-only' }, async ({ page }) => {
  const pair = await buildPair(PAIR_SPECS[0]!);
  await page.goto('/app');
  await chooseFiles(page, pair.original, pair.modified);
  await closeExport(page);
  await page.locator('#create').click();
  await expect(page.getByRole('status').filter({ hasText: 'Comparing two documents in your browser' })).toBeVisible();
  await expect(page.getByRole('heading', { name: 'creating redline' })).toBeVisible();
  await expect(page.locator('#create-label')).toHaveText(/^creating redline( · (\d+s|almost done))?$/);
  await expect(page.locator('#create-hint')).toBeHidden();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await expect(page.locator('#loading')).toBeHidden();
});

for (const spec of ALL_PAIR_SPECS) {
  test(`${spec.id}: both Word files pass every check, show in the viewer and download`, { tag: '@browser-only' }, async ({ page }) => {
    const errors = watchForErrors(page);
    const pair = await buildPair(spec);
    await compare(page, pair.original, pair.modified);

    // The checks: every check of both outputs, all passed.
    for (const [kind, output] of [['tracked', 'tracked-changes'], ['static', 'static-redline']] as const) {
      await expect(page.locator(`#report-${kind} li`)).toHaveCount(CHECKS_FOR[output].length);
      await expect(page.locator(`#report-${kind} li[data-passed="true"]`)).toHaveCount(CHECKS_FOR[output].length);
    }
    const total = CHECKS_FOR['tracked-changes'].length + CHECKS_FOR['static-redline'].length;
    await expect(page.locator('#checks-summary')).toHaveText(`${total} of ${total} checks passed`);

    // The viewer shows the static redline, cover page first.
    const viewer = page.locator('#doc');
    await expect(viewer.getByText('Comparison of documents')).toBeVisible();
    await expect(viewer.getByText('Original: original.docx')).toBeVisible();

    // The sidebar shows the counts, which are the ones on the cover page; the change counter steps through as many.
    if (spec.staticCounts) {
      let sum = 0;
      for (const [key, value] of Object.entries(spec.staticCounts)) {
        sum += value;
        await expect(page.locator(`#summary [data-count="${key}"]`)).toHaveText(String(value));
      }
      await expect(page.locator('#changes-total')).toHaveText(String(sum));
      await expect(viewer.getByText(`Insertions: ${spec.staticCounts.insertions}`)).toBeVisible();
      await expect(page.locator('#change-counter')).toHaveText(`${sum ? 1 : 0} / ${sum}`);
    }

    // Word, tracked changes: exactly the expected changes, each kind under its own author.
    const tracked = await download(page, 'tracked');
    expect(tracked.name).toBe('redline-tracked-changes.docx');
    const expectedParts = spec.id === 'text-box-change'
      ? fullExpectation({
          body: {
            deletions: ['Director'],
            insertions: ['Secretary'],
            movedFrom: [],
            movedTo: [],
            moveOrder: [],
            insertedRows: 0,
            deletedRows: 0,
            insertedParagraphMarks: 0,
            deletedParagraphMarks: 0,
          },
        })
      : fullExpectation(spec.expected);
    expect((await readTrackedChanges(tracked.bytes)).parts).toEqual(expectedParts);
    // Word, static redline: passes the Checker again here, outside the browser.
    const staticRedline = await download(page, 'static');
    expect(staticRedline.name).toBe('redline-static.docx');
    const coverTime = (await viewer.getByText(/^Compared: /).textContent())!.replace('Compared: ', '');
    const recheck = await checkStaticRedline({ original: pair.original, modified: pair.modified, output: staticRedline.bytes, originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: coverTime });
    expect(recheck.checks.filter((c) => !c.passed)).toEqual([]);
    expect((await checkTrackedChanges({ original: pair.original, modified: pair.modified, output: tracked.bytes })).passed).toBe(true);
    expect(errors).toEqual([]);
  });
}

test('each kind of tracked change has its own author, so Word colours them differently', { tag: '@browser-only' }, async ({ page }) => {
  const pair = await buildPair(pairById('moved-paragraph'));
  await compare(page, pair.original, pair.modified);
  const tracked = await download(page, 'tracked');
  const xml = new TextDecoder().decode((await unzip(tracked.bytes)).get('word/document.xml')!);
  expect(xml).toMatch(/<w:moveFrom [^>]*w:author="Redline \(moved\)"/);
  expect(xml).toMatch(/<w:moveTo [^>]*w:author="Redline \(moved\)"/);
  const word = await buildPair(pairById('one-word-change'));
  await compare(page, word.original, word.modified);
  const xml2 = new TextDecoder().decode((await unzip((await download(page, 'tracked')).bytes)).get('word/document.xml')!);
  expect(xml2).toMatch(/<w:ins [^>]*w:author="Redline \(inserted\)"/);
  expect(xml2).toMatch(/<w:del [^>]*w:author="Redline \(deleted\)"/);
});

test('a link inside a document cannot be followed from the viewer, and the page requests nothing from outside', { tag: '@browser-only' }, async ({ page, baseURL }) => {
  const outside: string[] = [];
  const site = new URL(baseURL!).origin + '/';
  page.on('request', (request) => {
    if (!request.url().startsWith(site) && !request.url().startsWith('blob:') && !request.url().startsWith('data:') && !request.url().startsWith('about:')) outside.push(request.url());
  });
  const pair = await buildPair(pairById('hyperlink-address-change'));
  await compare(page, pair.original, pair.modified);
  const viewer = page.locator('#doc');
  await expect(viewer.getByText('our website').first()).toBeVisible();
  // The link's words are shown, but there is nowhere for a click to go.
  expect(await viewer.locator('a[href]').count()).toBe(0);
  await viewer.getByText('our website').first().click({ force: true });
  await expect(viewer.getByText('Comparison of documents')).toBeVisible();
  expect(page.url()).toMatch(/\/app$/);
  expect(outside).toEqual([]);
});

test('the viewer keeps the words, structure and look of what the engine hands it, and nothing that runs, fetches, leads away or reaches the site', { tag: '@browser-only' }, async ({ page, baseURL }) => {
  const errors = watchForErrors(page);
  const outside: string[] = [];
  const site = new URL(baseURL!).origin + '/';
  page.on('request', (request) => {
    if (!request.url().startsWith(site) && !request.url().startsWith('blob:') && !request.url().startsWith('data:')) outside.push(request.url());
  });
  const hostile = pagedHtml(
    '@import url(https://outside.example/i.css); @font-face { font-family: Evil; src: url(https://outside.example/f.woff2) } ' +
      'p.x { color: rgb(200, 0, 100); background: url(https://outside.example/a.png); position: fixed; font-weight: bold; font-family: Evil } ' +
      ':host { display: none } html, body { background: rgb(1, 2, 3) } .rl-side, .rl-topbar, #viewer-title { display: none !important } ' +
      '[class~="rl-del"], [ data-chg ], p[hidden], [style*="top"], [data-legend=""] { display: none } ' +
      'p.y { position: sticky; top: 0; behavior: url(https://outside.example/x.htc); width: expression(alert(1)) }',
    '<p class="x rl-ins rl-cur is-loading" data-chg="7" data-legend="" onclick="window.hacked = 2" style="background-image: url(https://outside.example/b.png); position: fixed; top: 0">Clause one <a href="https://outside.example/" onmouseover="window.hacked = 3" ping="https://outside.example/p">a link</a></p>' +
      '<img src="https://outside.example/c.png" onerror="window.hacked = 4" /><img src="x" onerror="window.hacked = 5" /><img src="data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIG9ubG9hZD0id2luZG93LmhhY2tlZCA9IDgiLz4=" />' +
      '<iframe src="https://outside.example/"></iframe><object data="https://outside.example/d"></object><embed src="https://outside.example/e" /><form action="https://outside.example/"><input name="q" /><button formaction="https://outside.example/">go</button></form>' +
      '<link rel="stylesheet" href="https://outside.example/l.css" /><meta http-equiv="refresh" content="0;url=https://outside.example/" /><base href="https://outside.example/" />' +
      '<svg xmlns="http://www.w3.org/2000/svg" onload="window.hacked = 6"><script>window.hacked = 7</script></svg><style>.rl-docroot { display: none } @import url(https://outside.example/j.css);</style><p class="y">Clause two</p>',
    '<script>window.hacked = 1</script>',
  );
  await tamper(page, 'rendered', 'html', hostile);
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  const viewer = page.locator('#doc');
  // The words are shown, on a page, and keep the look the document gave them (its colour and weight).
  await expect(sheets(page)).toHaveCount(1);
  const first = viewer.getByText('Clause one a link');
  await expect(first).toBeVisible();
  await expect(first).toHaveCSS('color', 'rgb(200, 0, 100)');
  await expect(first).toHaveCSS('font-weight', '700');
  await expect(viewer.getByText('Clause two')).toBeVisible();
  await viewer.getByText('a link').click({ force: true });
  await viewer.getByText('a link').hover({ force: true });
  // Nothing that runs, fetches or leads away is left, in the elements or in the styles.
  expect(await viewer.locator('script, iframe, object, embed, form, input, button, svg, img, link, meta, base, a[href], [onclick], [onerror], [onmouseover], [onload]').count()).toBe(0);
  const found = await viewer.evaluate((host) => {
    const root = host.shadowRoot!;
    const elements = Array.from(root.querySelectorAll('*'));
    return {
      attributes: elements.flatMap((el) => Array.from(el.attributes).filter((a) => /^on|^href$|^src$|^action$|^formaction$|^ping$|^data$/.test(a.name) || /url\(|outside/.test(a.value)).map((a) => `${el.localName} ${a.name}`)),
      pinned: elements.filter((el) => /fixed|sticky/.test(getComputedStyle(el).position)).map((el) => el.localName),
      styles: Array.from(root.querySelectorAll('style')).map((style) => style.textContent ?? ''),
      fetched: elements.filter((el) => /url\(/.test(getComputedStyle(el).backgroundImage)).length,
    };
  });
  expect(found.attributes).toEqual([]);
  expect(found.pinned).toEqual([]);
  expect(found.fetched).toBe(0);
  // The document's rules are the first of the viewer's two style blocks; the document brought no third.
  expect(found.styles).toHaveLength(2);
  expect(found.styles[0]).toContain('font-weight: bold');
  expect(found.styles[0]).not.toMatch(/url\(|fixed|sticky|outside|expression|@import|@font-face|:host|html/);
  // Nor does a rule reach the viewer's own marks by another handle than their class.
  expect(found.styles[0]).not.toMatch(/\[\s*(class|hidden|style|data-chg|data-legend)/);
  // The document cannot pose as a change, as the current change, or as part of the site; and it cannot restyle the site.
  expect(await viewer.locator('[data-chg], [data-legend], .rl-ins, .rl-cur, .is-loading').count()).toBe(0);
  await expect(page.locator('#change-counter')).toHaveText('0 / 0');
  await expect(page.locator('.rl-side')).toBeVisible();
  await expect(page.locator('#viewer-title')).toBeVisible();
  await expect(page.locator('body')).not.toHaveCSS('background-color', 'rgb(1, 2, 3)');
  await expect(viewer).toBeVisible();
  expect(await page.evaluate(() => (window as unknown as { hacked?: number }).hacked)).toBeUndefined();
  expect(page.url()).toMatch(/\/app$/);
  expect(outside).toEqual([]);
  // Nothing threw. (Reading the engine's page, which the browser does without running or fetching anything in it,
  // is enough for the browser to report each script hook it would have refused: those reports are all there is.)
  expect(errors.filter((error) => !/Content Security Policy/.test(error))).toEqual([]);
});

test('a page from the engine that is not laid out for pages is not shown at all, and the files can still be downloaded', { tag: '@browser-only' }, async ({ page, baseURL }) => {
  const outside: string[] = [];
  const site = new URL(baseURL!).origin + '/';
  page.on('request', (request) => {
    if (!request.url().startsWith(site) && !request.url().startsWith('blob:') && !request.url().startsWith('data:')) outside.push(request.url());
  });
  const hostile =
    '<html xmlns="http://www.w3.org/1999/xhtml"><head><style>p.x { background: url(https://outside.example/a.png) }</style><script>window.hacked = 1</script></head><body>' +
    '<p class="x" onclick="window.hacked = 2">Clause one</p><img src="https://outside.example/c.png" onerror="window.hacked = 4" /><iframe src="https://outside.example/"></iframe></body></html>';
  await tamper(page, 'rendered', 'html', hostile);
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  await expect(page.locator('#viewer')).toBeHidden();
  await expect(page.locator('#viewer-tools')).toBeHidden();
  expect(await shownNodes(page)).toBe(0);
  await expect(page.getByRole('heading', { name: 'redline not shown' })).toBeVisible();
  await expect(page.locator('#viewer-message')).toHaveText('The redline passed its checks but could not be displayed here. You can still download it.');
  expect((await download(page, 'static')).name).toBe('redline-static.docx');
  expect(await page.evaluate(() => (window as unknown as { hacked?: number }).hacked)).toBeUndefined();
  expect(outside).toEqual([]);
});

test('showing the redline in the page never changes its words', { tag: '@browser-only' }, async ({ page }) => {
  // Words that look like link attributes must survive untouched in the viewer.
  const sentence = 'The corrective action = termination; set href="none" and ping=5 within thirty days.';
  const block = (text: string) => ({ blocks: [{ kind: 'p' as const, text: 'Schedule of remedies.' }, { kind: 'p' as const, text }] });
  const original = await buildDocx(block(sentence));
  const modified = await buildDocx(block(sentence.replace('thirty', 'sixty')));
  await compare(page, original, modified);
  const viewer = page.locator('#doc');
  await expect(viewer.getByText('The corrective action = termination; set href="none" and ping=5 within')).toBeVisible();
  await expect(viewer.locator('.rl-ins', { hasText: 'sixty' })).toBeVisible();
  await expect(viewer.locator('.rl-del', { hasText: 'thirty' })).toBeVisible();
});

test('a deletion and a move of underlined text are marked and counted like any other', async ({ page }) => {
  const under = (text: string) => ({ kind: 'rich' as const, text, runs: [{ text, underline: true }] });
  const moved = under('Each party shall keep the Confidential Information of the other party secret.');
  const filler = ['The Supplier shall provide the Services with reasonable skill and care.', 'The Customer shall pay the Fees within thirty days of the date of each invoice.', 'This Agreement is governed by the laws of England and Wales.'].map((text) => ({ kind: 'p' as const, text }));
  const original = await buildDocx({ blocks: [under('Governing law and jurisdiction of the courts'), moved, ...filler] });
  const modified = await buildDocx({ blocks: [under('Governing law and jurisdiction'), ...filler, moved] });
  await compare(page, original, modified);
  await expect(page.locator('#doc').getByText('Comparison of documents')).toBeVisible();
  const total = Number(await page.locator('#changes-total').textContent());
  expect(total).toBeGreaterThanOrEqual(2);
  await expect(page.locator('#change-counter')).toHaveText(`1 / ${total}`);
  // The marks are the document's own, as Word shows them: red for a deletion, green for a move.
  await expect(page.locator('#doc .rl-del[data-chg]', { hasText: 'of the courts' })).toHaveCSS('color', 'rgb(255, 0, 0)');
  // Both ends of the move are found, and they are one change.
  const from = page.locator('#doc .rl-mvf[data-chg]', { hasText: 'Each party shall keep' });
  const to = page.locator('#doc .rl-mvt[data-chg]', { hasText: 'Each party shall keep' });
  await expect(from).toHaveCSS('color', 'rgb(0, 128, 0)');
  await expect(to).toHaveCSS('color', 'rgb(0, 128, 0)');
  expect(await from.first().getAttribute('data-chg')).toBe(await to.first().getAttribute('data-chg'));
});

test('files cannot be changed while a comparison runs, and choosing a new file clears the old results', async ({ page }) => {
  const pair = await buildPair(PAIR_SPECS[0]!);
  await page.goto('/app');
  await chooseFiles(page, pair.original, pair.modified);
  await closeExport(page);
  await page.locator('#create').click();
  // While it runs: both file inputs, the remove buttons and the create button are disabled.
  await expect(page.locator('#original')).toBeDisabled();
  await expect(page.locator('#modified')).toBeDisabled();
  await expect(page.locator('#remove-original')).toBeDisabled();
  await expect(page.locator('#create')).toBeDisabled();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await expect(page.locator('#viewer')).toBeVisible();
  await openExport(page);
  await expect(page.locator('#section-export')).toBeVisible();
  // Choosing a different file afterwards: the previous results, links and status go.
  await page.locator('#original').setInputFiles({ name: 'another.docx', mimeType: DOCX_MIME, buffer: Buffer.from(pair.modified) });
  await expect(page.locator('#viewer')).toBeHidden();
  await expect(page.getByRole('heading', { name: 'Bring two drafts.' })).toBeVisible();
  await expect(page.locator('#status')).toHaveText('');
  await expect(page.locator('#section-export')).toBeHidden();
  await expect(page.locator('#section-checks')).toBeHidden();
  expect(await shownNodes(page)).toBe(0);
  expect(await page.locator('#download-report').getAttribute('href')).toBeNull();
  await expect(page.locator('#name-original')).toHaveText('another');
});

test('the workspace fits a narrow phone screen without scrolling sideways, before and after a redline', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 800 });
  await page.goto('/app');
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
  const pair = await buildPair(pairById('several-changes'));
  await compare(page, pair.original, pair.modified);
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
  // Every control is still on the screen.
  for (const id of ['pages-all', 'pages-changed', 'page-dark', 'page-light', 'prev-change', 'next-change']) {
    const box = (await page.locator(`#${id}`).boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(0);
    expect(box.x + box.width).toBeLessThanOrEqual(360);
  }
  // A page of the document is wider than the phone: it is shown whole, smaller, with its shape kept.
  const sheet = (await sheets(page).first().boundingBox())!;
  expect(sheet.x).toBeGreaterThanOrEqual(0);
  expect(sheet.x + sheet.width).toBeLessThanOrEqual(360);
  expect(sheet.height / sheet.width).toBeGreaterThan(1.25);
  // The arrows still find the change: the whole page scrolls to it.
  await closeExport(page);
  await page.locator('#next-change').click();
  await expect(page.locator('#change-counter')).toHaveText(/^2 \/ \d+$/);
  await expect(page.locator('#doc .rl-cur').first()).toBeInViewport();
});

test('the checks read in plain English, open and close, and can be downloaded as a text file', async ({ page }) => {
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  await openExport(page);
  const toggle = page.getByRole('button', { name: '15 of 15 checks passed' });
  await expect(toggle).toHaveAttribute('aria-expanded', 'false');
  await expect(page.locator('#rl-checklist')).toBeHidden();
  await toggle.click();
  await expect(toggle).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('#report-tracked li[data-check="accept-all"]')).toHaveText('Accepting every change reproduces the modified document');
  await expect(page.locator('#report-tracked li[data-check="accept-all"]').getByRole('img', { name: 'Passed' })).toBeVisible();
  await expect(page.locator('#report-static li[data-check="cover-page"]')).toContainText('its counts match the redline');
  await expect(page.locator('#group-static')).toContainText('static redline · pdf');
  await expect(page.locator('#verdict-static')).toHaveText('all passed');
  await expect(page.locator('#verdict-tracked')).toHaveText('all passed');

  const text = await downloadReport(page);
  expect(text).toContain('Original: original.docx');
  expect(text).toContain('Output: Word file with the static redline');
  expect(text).toContain('Output: Word file with tracked changes');
  expect(text).toContain('Overall: all checks passed');
  expect(text).toContain('Rejecting every change reproduces the original document: passed');
  expect(text).toContain('Counted independently: 1 insertions, 1 deletions, 0 moves, 0 formatting changes.');
  await toggle.click();
  await expect(page.locator('#rl-checklist')).toBeHidden();
});

test.describe('reading the redline', { tag: '@browser-only' }, () => {
  test('the arrows step through the changes, wrap around, ring the current one and bring it into view', async ({ page }) => {
    const pair = await buildPair(pairById('several-changes'));
    await compare(page, pair.original, pair.modified);
    const counter = page.locator('#change-counter');
    const total = Number((await page.locator('#changes-total').textContent())!);
    expect(total).toBe(16);
    await expect(counter).toHaveText(`1 / ${total}`);
    await expect(page.locator('#doc [data-chg="1"]')).toHaveClass(/rl-cur/);
    await closeExport(page);
    await page.getByRole('button', { name: 'Next change' }).click();
    await expect(counter).toHaveText(`2 / ${total}`);
    await expect(page.locator('#doc .rl-cur')).toHaveCount(1);
    await expect(page.locator('#doc [data-chg="2"]')).toHaveClass(/rl-cur/);
    await closeExport(page);
    await page.getByRole('button', { name: 'Previous change' }).click();
    await closeExport(page);
    await page.getByRole('button', { name: 'Previous change' }).click();
    await expect(counter).toHaveText(`${total} / ${total}`);
    await expect(page.locator(`#doc [data-chg="${total}"]`)).toBeInViewport();
    await closeExport(page);
    await page.getByRole('button', { name: 'Next change' }).click();
    await expect(counter).toHaveText(`1 / ${total}`);
    // The marks carry the design's classes, and the legend on the cover page is not a change.
    await expect(page.locator('#doc .rl-ins[data-chg]').first()).toBeVisible();
    await expect(page.locator('#doc .rl-del[data-chg]').first()).toBeVisible();
    expect(await page.locator('#doc [data-legend][data-chg]').count()).toBe(0);
  });

  test('a delayed scroll event cannot undo Next for changes on the same line', async ({ page }) => {
    await page.emulateMedia({ reducedMotion: 'reduce' });
    const pair = await buildPair(pairById('one-word-change'));
    await compare(page, pair.original, pair.modified);
    const counter = page.locator('#change-counter');
    await expect(counter).toHaveText('1 / 2');
    await page.getByRole('button', { name: 'Next change' }).click();
    const second = page.locator('#doc [data-chg="2"]').first();
    await expect(second).toBeInViewport();
    await page.locator('#viewer').evaluate(async (viewer) => {
      const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
      await frame();
      viewer.dispatchEvent(new Event('scrollend'));
      viewer.dispatchEvent(new Event('scroll'));
      await frame();
    });
    await expect(counter).toHaveText('2 / 2');
    await expect(second).toHaveClass(/rl-cur/);
  });

  test('a move is one change, and both of its ends are ringed', async ({ page }) => {
    const pair = await buildPair(pairById('moved-paragraph'));
    await compare(page, pair.original, pair.modified);
    await expect(page.locator('#change-counter')).toHaveText('1 / 1');
    await expect(page.locator('#doc .rl-mvf.rl-cur')).toHaveCount(1);
    await expect(page.locator('#doc .rl-mvt.rl-cur')).toHaveCount(1);
    await expect(page.locator('#doc .rl-mvf:not([data-legend])')).toHaveAttribute('data-chg', '1');
    await expect(page.locator('#doc .rl-mvt:not([data-legend])')).toHaveAttribute('data-chg', '1');
  });

  test('the counter follows scrolling by hand, without a ring, and the next arrow carries on from there', async ({ page }) => {
    const contract = await buildLargeContract();
    await page.goto('/app');
    await chooseFiles(page, contract.original, contract.modified);
    await closeExport(page);
    await page.locator('#create').click();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 90_000 });
    const counter = page.locator('#change-counter');
    await expect(counter).toHaveText(/^1 \/ \d+$/);
    // The viewer takes the keyboard: it can be focused and scrolled with the keys.
    await expect(page.locator('#viewer')).toHaveAttribute('aria-label', 'Redline of modified');
    await page.locator('#viewer').focus();
    await expect(page.locator('#viewer')).toBeFocused();
    // PageDown scrolls asynchronously. Wait for the actual end of the gesture
    // before issuing a second scroll, even on a busy browser runner.
    await page.locator('#viewer').evaluate((viewer) => {
      viewer.addEventListener('scrollend', () => viewer.setAttribute('data-key-scroll-ended', 'yes'), { once: true });
    });
    await page.keyboard.press('PageDown');
    await expect(page.locator('#viewer')).toHaveAttribute('data-key-scroll-ended', 'yes');
    await expect.poll(() => page.locator('#viewer').evaluate((viewer) => viewer.scrollTop)).toBeGreaterThan(100);
    // Scroll a long way down by hand.
    await page.locator('#viewer').evaluate((viewer) => viewer.scrollTo(0, viewer.scrollHeight / 2));
    await expect(counter).not.toHaveText(/^1 \//);
    await expect(page.locator('#doc .rl-cur')).toHaveCount(0);
    // It is the change nearest the top third of the view (worked out here independently). The counter is brought up
    // to date just after the scrolling comes to rest, so the two are compared until they agree, not at one instant.
    const nearest = (): Promise<number> =>
      page.evaluate(() => {
        const viewer = document.getElementById('viewer')!;
        const line = viewer.getBoundingClientRect().top + viewer.clientHeight / 3;
        const firstOf = new Map<number, number>();
        for (const mark of Array.from(document.getElementById('doc')!.shadowRoot!.querySelectorAll<HTMLElement>('[data-chg]'))) {
          const number = Number(mark.dataset.chg);
          if (!firstOf.has(number)) firstOf.set(number, Math.abs(mark.getBoundingClientRect().top - line));
        }
        return [...firstOf.entries()].sort((a, b) => a[1] - b[1])[0]![0];
      });
    const shown = async (): Promise<number> => Number((await counter.textContent())!.split(' / ')[0]);
    await expect.poll(async () => (await shown()) - (await nearest())).toBe(0);
    const here = await shown();
    expect(here).toBeGreaterThan(10);
    await closeExport(page);
    await page.getByRole('button', { name: 'Next change' }).click();
    await expect(counter).toHaveText(new RegExp(`^${here + 1} /`));
    await expect(page.locator(`#doc [data-chg="${here + 1}"]`).first()).toHaveClass(/rl-cur/);
    await expect(page.locator(`#doc [data-chg="${here + 1}"]`).first()).toBeInViewport();
  });

  test('the page is the document\'s own white unless a dark one is asked for; that choice and the format are remembered after a reload, and the app stays dark', async ({ page }) => {
    const pair = await buildPair(pairById('several-changes'));
    await compare(page, pair.original, pair.modified);
    await expect(page.getByRole('button', { name: 'Light page' })).toHaveAttribute('aria-pressed', 'true');
    await expect(page.getByRole('button', { name: 'all pages' })).toHaveAttribute('aria-pressed', 'true');
    const sheet = sheets(page).first();
    // As in Word: a white page, blue for what was inserted, red for what was deleted.
    await expect(sheet).toHaveCSS('background-color', 'rgb(255, 255, 255)');
    await expect(sheet).toHaveCSS('filter', 'none');
    await expect(page.locator('#doc .rl-ins[data-chg]').first()).toHaveCSS('color', 'rgb(0, 0, 255)');
    await expect(page.locator('#doc .rl-ins[data-chg]').first()).toHaveCSS('text-decoration-style', 'double');
    await expect(page.locator('#doc .rl-del[data-chg]').first()).toHaveCSS('color', 'rgb(255, 0, 0)');
    await expect(page.locator('#doc .rl-del[data-chg]').first()).toHaveCSS('text-decoration-line', 'line-through');
    // The dark page is the same page with its colours turned over; the document underneath is not changed.
    await closeExport(page);
    await page.getByRole('button', { name: 'Dark page' }).click();
    await expect(sheet).not.toHaveCSS('filter', 'none');
    await expect(sheet).toHaveCSS('background-color', 'rgb(255, 255, 255)');
    await expect(page.locator('#doc .rl-ins[data-chg]').first()).toHaveCSS('color', 'rgb(0, 0, 255)');
    await expect(page.locator('.rl-main')).toHaveCSS('color', 'rgb(244, 241, 238)');
    await pickFormat(page, 'static');
    await expect(page.locator('#download')).toHaveText('Download Word, static');

    await page.reload();
    await chooseFiles(page, pair.original, pair.modified);
    await closeExport(page);
    await page.locator('#create').click();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
    await expect(page.getByRole('button', { name: 'Dark page' })).toHaveAttribute('aria-pressed', 'true');
    await expect(sheets(page).first()).not.toHaveCSS('filter', 'none');
    await expect(page.locator('#download')).toHaveText('Download Word, static');
    await closeExport(page);
    await page.getByRole('button', { name: 'Light page' }).click();
    await expect(sheets(page).first()).toHaveCSS('filter', 'none');
  });

  test('the export panel opens and closes from the keyboard, and shows which format is chosen', async ({ page }) => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    await compare(page, pair.original, pair.modified);
    const opener = page.locator('#export-open');
    const sheet = page.getByRole('dialog', { name: 'Export' });
    const formats = page.getByRole('radiogroup', { name: 'Format' });
    await expect(page.locator('#download')).toHaveText('Download PDF');
    await expect(sheet).toBeHidden();
    await opener.focus();
    await page.keyboard.press('Enter');
    await expect(sheet).toBeVisible();
    await expect(page.locator('#export-close')).toBeFocused();
    await expect(formats.getByRole('radio')).toHaveText([/PDF\s*The full redline, with a cover page/, /PDF, changed pages\s*The cover page and only the pages with changes/, /Word, static redline\s*Marked up, with no tracked changes inside/, /Word, tracked changes\s*Accept or reject each change in Word/, /Issues list, Word\s*A table of the changes, clause by clause/, /Issues list, spreadsheet\s*The same table for Excel or Google Sheets/, /Clean copy, Word\s*The modified draft without its hidden data/]);
    // What is sent, and when, stands beside the button that sends it.
    await expect(sheet).toContainText('Word files and the changed-pages PDF are offered only when every check on them passes; the full PDF is still offered with a notice if its text check flags anything. Making a PDF sends the static redline to our server, where it is deleted straight after conversion.');
    await page.keyboard.press('Tab');
    await expect(formats.getByRole('radio', { name: /^PDF/ }).first()).toBeFocused();
    await page.keyboard.press('ArrowDown');
    await page.keyboard.press('ArrowDown');
    await expect(formats.getByRole('radio', { name: /Word, static redline/ })).toHaveAttribute('aria-checked', 'true');
    await page.keyboard.press('Escape');
    await expect(sheet).toBeHidden();
    await expect(opener).toBeFocused();
    // A press outside closes it too.
    await opener.click();
    await page.mouse.click(40, 700);
    await expect(sheet).toBeHidden();
    await opener.click();
    await formats.getByRole('radio', { name: /Word, tracked changes/ }).click();
    await expect(page.locator('#download')).toHaveText('Download Word, tracked');
    await expect(formats.getByRole('radio', { name: /Word, static redline/ })).toHaveAttribute('aria-checked', 'false');
  });
});

/** The words of a Word file's main text, as typed, with all white space taken out: read here from the file itself. */
async function wordsOf(docx: Uint8Array): Promise<string> {
  const xml = new TextDecoder().decode((await unzip(docx)).get('word/document.xml')!);
  const unescape = (text: string): string => text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  return Array.from(xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g), (match) => unescape(match[1]!)).join('').replace(/\s+/g, '');
}

/**
 * What each page of the viewer holds: the words of its main text (without the header and footer that repeat on every
 * page, the footnotes and their reference marks, and the numbers the viewer types before list items), whether it is
 * shown, and which changes are on it.
 */
async function readSheets(page: Page): Promise<{ words: string; shown: boolean; changes: number[]; rows: number[] }[]> {
  return page.locator('#doc').evaluate((host) =>
    Array.from(host.shadowRoot!.querySelectorAll<HTMLElement>('.page-box')).map((box) => {
      const copy = box.querySelector(':scope > .page-content')!.cloneNode(true) as HTMLElement;
      for (const marker of Array.from(copy.querySelectorAll('[data-list-marker], .footnote-ref'))) marker.remove();
      return {
        words: copy.textContent!.replace(/\s+/g, ''),
        shown: box.getBoundingClientRect().height > 0,
        changes: Array.from(new Set(Array.from(box.querySelectorAll<HTMLElement>('[data-chg]'), (mark) => Number(mark.dataset.chg)))),
        rows: Array.from(box.querySelectorAll('tr'), (row) => row.children.length),
      };
    }),
  );
}

/** The same Word file with every word set in the given font and size, unless a style says otherwise: as a document written in that font would be. */
async function inFont(docx: Uint8Array, font: string, points: number): Promise<Uint8Array> {
  const files = await unzip(docx);
  const styles = new TextDecoder().decode(files.get('word/styles.xml')!);
  expect(styles).toContain('<w:rPrDefault/>');
  files.set('word/styles.xml', new TextEncoder().encode(styles.replace('<w:rPrDefault/>', `<w:rPrDefault><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="${points * 2}"/><w:szCs w:val="${points * 2}"/></w:rPr></w:rPrDefault>`)));
  return zip(files);
}

test.describe('the pages', { tag: '@browser-only' }, () => {
  // A contract of some twelve pages with three changes: near the start, in the middle and at the very end.
  const clause = (n: number, days = 'thirty'): string => `Clause ${n}. The Supplier shall deliver the services described in schedule ${n} within ${days} Business Days of the request, and the Customer shall pay for them within ${days} days of the invoice for schedule ${n}.`;
  const contract = (changed: number[]) => ({ blocks: Array.from({ length: 300 }, (_, i) => ({ kind: 'p' as const, text: clause(i + 1, changed.includes(i + 1) ? 'sixty' : 'thirty') })) });

  test('the redline is shown as the pages of the document, in its own font and size, with the cover page first', async ({ page }) => {
    // Wide enough for the page, at its real size, between the list and the panel.
    await page.setViewportSize({ width: 1720, height: 900 });
    const errors = watchForErrors(page);
    const pair = await buildPair(pairById('several-changes'));
    await compare(page, pair.original, pair.modified);
    await expect(sheets(page)).toHaveCount(2);
    await expect(sheets(page).nth(0)).toContainText('Comparison of documents');
    await expect(sheets(page).nth(0)).not.toContainText('This Services Agreement is made between');
    await expect(sheets(page).nth(1)).toContainText('This Services Agreement is made between');
    await expect(page.locator('#doc .rl-pagelabel')).toHaveText(['page 1 of 2', 'page 2 of 2']);
    // A page has the size and shape of the paper (A4 here: 210 by 297 mm at 96 dots to the inch), however little is on it.
    const box = (await sheets(page).nth(0).boundingBox())!;
    expect(Math.round(box.width)).toBe(794);
    expect(Math.round(box.height)).toBe(1123);
    // Every word of the Word file is on the pages, once, in order.
    expect((await readSheets(page)).map((one) => one.words).join('')).toBe(await wordsOf((await download(page, 'static')).bytes));
    expect(errors).toEqual([]);
  });

  test('the words are in the document\'s own font and size, and a document in a larger font takes more pages', async ({ page }) => {
    // Wide enough for the page, at its real size, between the list and the panel.
    await page.setViewportSize({ width: 1720, height: 900 });
    const pair = await buildPair(pairById('several-changes'));
    const sizes: number[] = [];
    for (const [font, points] of [['Courier New', 9], ['Georgia', 15]] as const) {
      await compare(page, await inFont(pair.original, font, points), await inFont(pair.modified, font, points));
      const body = page.locator('#doc').getByText('This Services Agreement is made between');
      expect(await body.evaluate((el) => getComputedStyle(el).fontFamily)).toContain(font);
      // Word counts in points, 72 to the inch; the screen in dots, 96 to the inch.
      expect(await body.evaluate((el) => parseFloat(getComputedStyle(el).fontSize))).toBeCloseTo(points * (96 / 72), 1);
      // The site's own words are not in the document's font, and the document's are not in the site's.
      expect(await page.locator('#viewer-title').evaluate((el) => getComputedStyle(el).fontFamily)).not.toContain(font);
      expect(await body.evaluate((el) => getComputedStyle(el).fontFamily)).not.toContain('Mona Sans');
      sizes.push((await body.boundingBox())!.height);
    }
    expect(sizes[1]!).toBeGreaterThan(sizes[0]! * 1.4);
  });

  test('a font this computer lacks is replaced by its open look-alike, fetched from this site and only when the document uses it', async ({ page, baseURL }) => {
    const fonts: string[] = [];
    const outside: string[] = [];
    const site = new URL(baseURL!).origin + '/';
    page.on('request', (request) => {
      const url = request.url();
      if (url.startsWith(`${site}fonts/standins/`)) fonts.push(url.slice(`${site}fonts/standins/`.length));
      else if (!url.startsWith(site) && !url.startsWith('blob:') && !url.startsWith('data:')) outside.push(url);
    });
    const pair = await buildPair(pairById('several-changes'));
    // No computer has a font of this name, and there is no look-alike for it: the browser is left to choose, and nothing is fetched for it.
    await compare(page, await inFont(pair.original, 'Zzyzx Grotesk', 11), await inFont(pair.modified, 'Zzyzx Grotesk', 11));
    const body = page.locator('#doc').getByText('This Services Agreement is made between');
    await expect(body).toBeVisible();
    expect(fonts.filter((file) => !/^Liberation(Serif|Sans)-/.test(file))).toEqual([]);
    const before = fonts.length;
    // Calibri is not on this machine (it is not an open font). Its look-alike is Carlito, which has the same measurements.
    const has = (name: string): Promise<boolean> => page.evaluate((family) => new FontFace('probe', `local("${family}")`).load().then(() => true, () => false), name);
    expect(await has('Calibri')).toBe(false);
    await compare(page, await inFont(pair.original, 'Calibri', 11), await inFont(pair.modified, 'Calibri', 11));
    await expect(body).toBeVisible();
    expect(await body.evaluate((el) => getComputedStyle(el).fontFamily)).toContain('Calibri');
    const fetched = fonts.slice(before);
    expect(fetched).toContain('Carlito-Regular.woff2');
    // Only the faces the document uses are fetched: nothing of the look-alikes for fonts it does not name.
    expect(fetched.filter((file) => !/^(Carlito|LiberationSerif|LiberationSans)-/.test(file))).toEqual([]);
    // The look-alike is in use under the document's name for the font, and the line is as wide as Carlito makes it.
    const used = await page.evaluate(async () => {
      const faces = Array.from(document.fonts).filter((face) => face.family.replace(/["']/g, '') === 'Calibri');
      const carlito = new FontFace('Carlito Direct', 'url("/fonts/standins/Carlito-Regular.woff2")');
      document.fonts.add(await carlito.load());
      const measure = (font: string): number => {
        const context = document.createElement('canvas').getContext('2d')!;
        context.font = font;
        return context.measureText('This Services Agreement is made between the parties').width;
      };
      return { loaded: faces.filter((face) => face.status === 'loaded').length, registered: faces.length, calibri: measure('40px Calibri'), carlito: measure('40px "Carlito Direct"'), fallback: measure('40px monospace') };
    });
    expect(used.registered).toBe(4);
    expect(used.loaded).toBeGreaterThanOrEqual(1);
    expect(used.calibri).toBeCloseTo(used.carlito, 1);
    expect(used.calibri).not.toBeCloseTo(used.fallback, 0);
    expect(outside).toEqual([]);
  });

  test('"changed pages" shows the cover page and only the pages that hold a change, says which are left out, and sends nothing anywhere', async ({ page }) => {
    const sent: string[] = [];
    let downloads = 0;
    page.on('request', (request) => {
      if (request.method() !== 'GET') sent.push(`${request.method()} ${new URL(request.url()).pathname}`);
    });
    page.on('download', () => downloads++);
    await compare(page, await buildDocx(contract([])), await buildDocx(contract([4, 150, 300])));
    const all = await readSheets(page);
    const total = all.length;
    expect(total).toBeGreaterThanOrEqual(8);
    expect(all.every((one) => one.shown)).toBe(true);
    // Worked out here, from the words on the pages: the changed clauses say "sixty", and no other clause does.
    const changed = all.map((one, index) => (index > 0 && one.words.includes('sixty') ? index + 1 : 0)).filter(Boolean);
    for (const n of [4, 150, 300]) expect(changed.some((number) => all[number - 1]!.words.includes(`Clause${n}.`) || all[number - 2]!.words.includes(`Clause${n}.`)), `clause ${n}`).toBe(true);
    // And those are the pages the viewer has marks on.
    expect(all.map((one, index) => (index > 0 && one.changes.length ? index + 1 : 0)).filter(Boolean)).toEqual(changed);
    expect(changed.length).toBeGreaterThanOrEqual(2);
    expect(changed.length).toBeLessThanOrEqual(6);
    const switchTo = page.getByRole('button', { name: /^changed pages/ });
    await expect(switchTo).toHaveText(`changed pages · ${changed.length} of ${total}`);
    await expect(switchTo).toHaveAttribute('aria-pressed', 'false');
    await expect(page.locator('#doc .rl-gap')).toHaveCount(0);

    await switchTo.click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    await expect(switchTo).toHaveAttribute('aria-pressed', 'true');
    await expect(page.getByRole('button', { name: 'all pages' })).toHaveAttribute('aria-pressed', 'false');
    const some = await readSheets(page);
    // The cover page and every page with a change are shown; no other page is; no change is out of sight.
    expect(some.map((one, index) => (one.shown ? index + 1 : 0)).filter(Boolean)).toEqual([1, ...changed]);
    expect(some.filter((one) => !one.shown).flatMap((one) => one.changes)).toEqual([]);
    await expect(sheets(page).nth(0)).toContainText('Comparison of documents');
    // The page numbers are those of the whole document, and each run of pages left out is named where it was.
    await expect(page.locator('#doc .rl-pagelabel:visible')).toHaveText([1, ...changed].map((n) => `page ${n} of ${total}`));
    const gaps = await page.locator('#doc .rl-gap').allTextContents();
    const named = gaps.flatMap((text) => {
      const one = /^Page (\d+) has no marked changes$/.exec(text);
      const two = /^Pages (\d+) (and|to) (\d+) have no marked changes$/.exec(text);
      expect(one ?? two, text).not.toBeNull();
      const [from, to] = one ? [Number(one[1]), Number(one[1])] : [Number(two![1]), Number(two![3])];
      return Array.from({ length: to - from + 1 }, (_, i) => from + i);
    });
    expect(named).toEqual(Array.from({ length: total }, (_, i) => i + 1).filter((n) => n !== 1 && !changed.includes(n)));
    // Every change can still be stepped through, and each is on the screen when reached.
    const stops = Number((await page.locator('#change-counter').textContent())!.split(' / ')[1]);
    expect(stops).toBeGreaterThanOrEqual(3);
    for (let pressed = 1; pressed <= stops; pressed++) {
      await closeExport(page);
      await page.getByRole('button', { name: 'Next change' }).click();
      const n = (pressed % stops) + 1;
      await expect(page.locator('#change-counter')).toHaveText(`${n} / ${stops}`);
      await expect(page.locator(`#doc [data-chg="${n}"]`).first()).toBeInViewport();
    }
    // Back to all pages: everything is shown again, and nothing was sent or downloaded.
    await closeExport(page);
    await page.getByRole('button', { name: 'all pages' }).click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    expect((await readSheets(page)).every((one) => one.shown)).toBe(true);
    await expect(page.locator('#doc .rl-gap')).toHaveCount(0);
    expect(sent).toEqual([]);
    expect(downloads).toBe(0);

    // A new comparison starts on all pages again.
    await switchTo.click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    await closeExport(page);
    await page.locator('#create-again').click();
    await expect(page.locator('#loading')).toBeVisible();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
    await expect(page.getByRole('button', { name: 'all pages' })).toHaveAttribute('aria-pressed', 'true');
    expect((await readSheets(page)).every((one) => one.shown)).toBe(true);
  });

  test('a change in a header is one change, and its page is a changed page', async ({ page }) => {
    const pair = await buildPair(pairById('header-change'));
    await compare(page, pair.original, pair.modified);
    const all = await readSheets(page);
    await expect(page.getByRole('button', { name: /^changed pages/ })).toHaveText(`changed pages · ${all.length - 1} of ${all.length}`);
    await expect(page.locator('#change-counter')).toHaveText(`1 / ${await page.locator('#changes-total').textContent()}`);
  });

  test('a change in a header that repeats on every page makes a changed page of the first page it is on, not of every page; a change in the text still keeps its own page', async ({ page }) => {
    const original = await buildDocx({ ...contract([]), header: 'Draft 1 - Confidential', footer: 'Alpha Holdings Limited' });
    const modified = await buildDocx({ ...contract([150]), header: 'Draft 2 - Confidential', footer: 'Alpha Holdings Limited' });
    await compare(page, original, modified);
    const all = await readSheets(page);
    const total = all.length;
    expect(total).toBeGreaterThanOrEqual(8);
    // Every page after the cover prints the header, with its change.
    const headers = await page.locator('#doc').evaluate((host) => Array.from(host.shadowRoot!.querySelectorAll('.page-box'), (box) => box.querySelectorAll('.page-header :is(.rl-ins, .rl-del)').length));
    expect(headers[0]).toBe(0);
    expect(headers.slice(1).every((marks) => marks >= 2)).toBe(true);
    // The pages with the changed clause, worked out from their words; they are well into the document.
    const inText = all.map((one, index) => (one.words.includes('sixty') ? index + 1 : 0)).filter(Boolean);
    expect(inText.length).toBeGreaterThanOrEqual(1);
    expect(inText[0]).toBeGreaterThan(3);
    const kept = [1, 2, ...inText];
    const switchTo = page.getByRole('button', { name: /^changed pages/ });
    await expect(switchTo).toHaveText(`changed pages · ${kept.length - 1} of ${total}`);
    await switchTo.click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    expect((await readSheets(page)).map((one, index) => (one.shown ? index + 1 : 0)).filter(Boolean)).toEqual(kept);
    // The line in place of the pages left out says why they could be: the change in their header was shown before.
    const gaps = await page.locator('#doc .rl-gap').allTextContents();
    expect(gaps.length).toBeGreaterThanOrEqual(1);
    for (const text of gaps) expect(text).toMatch(/^Pages? \d+( (and|to) \d+)? (has|have) no marked changes other than a header or footer change shown on an earlier page$/);
    // The header's change is one change still, and stepping to it shows it on a page that is in view.
    const stops = Number((await page.locator('#change-counter').textContent())!.split(' / ')[1]);
    expect(stops).toBe(Number(await page.locator('#changes-total').textContent()));
    for (let pressed = 1; pressed <= stops; pressed++) {
      await closeExport(page);
      await page.getByRole('button', { name: 'Next change' }).click();
      const n = (pressed % stops) + 1;
      await expect(page.locator('#change-counter')).toHaveText(`${n} / ${stops}`);
      await expect(page.locator(`#doc [data-chg="${n}"]`).first()).toBeInViewport();
    }
  });

  test('with no change in the documents there are no changed pages to show', async ({ page }) => {
    const same = await buildDocx(contract([]));
    await compare(page, same, same);
    await expect(page.locator('#changes-total')).toHaveText('0');
    await expect(page.getByRole('button', { name: 'changed pages', exact: true })).toBeDisabled();
    await expect(page.getByRole('button', { name: 'changed pages', exact: true })).toHaveText('changed pages');
    // Nor is there a changed-pages PDF to download: the other three formats are offered as ever.
    await openExport(page);
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeDisabled();
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toContainText('Not offered: the redline has no changes');
    for (const format of ['pdf', 'static', 'tracked']) await expect(page.locator(`#download-menu [data-format="${format}"]`)).toBeEnabled();
    await page.keyboard.press('Escape');
    await expect(page.getByRole('button', { name: 'all pages' })).toHaveAttribute('aria-pressed', 'true');
    expect((await readSheets(page)).every((one) => one.shown)).toBe(true);
  });

  test('a table row that runs over several pages is split across them, with its columns kept and no page left blank', async ({ page }) => {
    const sentence = (n: number): string => `Item ${n}: the Supplier shall deliver the services described in schedule ${n} within ${n + 10} Business Days of the request.`;
    // One row whose first cell holds 140 paragraphs, some five pages of them.
    const long = Array.from({ length: 140 }, (_, i) => sentence(i + 1)).join('\n');
    const blocks = (fee: string) => ({ blocks: [{ kind: 'p' as const, text: 'Schedule of services.' }, { kind: 'table' as const, rows: [['Services', 'Notes'], [long, ''], ['Monthly fee', fee]] }, { kind: 'p' as const, text: 'End of schedule.' }] });
    await compare(page, await buildDocx(blocks('USD 1,500')), await buildDocx(blocks('USD 2,500')));
    const all = await readSheets(page);
    expect(all.length).toBeGreaterThanOrEqual(4); // the cover page, then a row several pages long
    // Every page has words on it; every page the table is on is full of them, and every row on it has both columns;
    // and the pages together are the document. (The line before the table stands alone on its page: the engine
    // starts a table it has to cut on a fresh page.)
    for (const one of all) expect(one.words.length).toBeGreaterThan(0);
    const withTable = all.filter((one) => one.rows.length > 0);
    expect(withTable.length).toBeGreaterThanOrEqual(3);
    for (const one of withTable.slice(0, -1)) expect(one.words.length).toBeGreaterThan(1500);
    expect(all.flatMap((one) => one.rows).every((cells) => cells === 2)).toBe(true);
    expect(all.map((one) => one.words).join('')).toBe(await wordsOf((await download(page, 'static')).bytes));
    await expect(sheets(page).last()).toContainText('End of schedule.');
    await expect(page.locator('#change-counter')).toHaveText('1 / 2');
    // No page is longer than the paper, and only the last holds the change (the fee).
    await expect(page.locator('#doc .rl-pagelabel')).toHaveText(all.map((_, index) => `page ${index + 1} of ${all.length}`));
    await expect(page.getByRole('button', { name: /^changed pages/ })).toHaveText(`changed pages · 1 of ${all.length}`);
  });

  /** The piece of the redline can be read: it is on the screen, inside its page, and nothing lies over it. */
  async function expectReadable(piece: Locator, box: Locator): Promise<void> {
    await piece.scrollIntoViewIfNeeded();
    await expect(piece).toBeInViewport();
    const at = (await piece.boundingBox())!;
    const around = (await box.boundingBox())!;
    expect(at.y).toBeGreaterThan(around.y);
    expect(at.y + at.height).toBeLessThan(around.y + around.height);
    const onTop = await piece.evaluate((el) => {
      const r = el.getBoundingClientRect();
      const hit = (el.getRootNode() as ShadowRoot).elementFromPoint(r.left + 2, r.top + r.height / 2);
      return !!hit && (hit === el || el.contains(hit) || hit.contains(el));
    });
    expect(onTop).toBe(true);
  }

  test('a single paragraph in a table that is taller than the paper runs on over the pages, and its last words can be read', async ({ page }) => {
    // Wide enough for the page, at its real size, between the list and the panel.
    await page.setViewportSize({ width: 1720, height: 900 });
    const sentence = (n: number): string => `Item ${n}: the Supplier shall deliver the services described in schedule ${n} within ${n + 10} Business Days of the request. `;
    const long = Array.from({ length: 140 }, (_, i) => sentence(i + 1)).join('');
    const blocks = (last: string) => ({ blocks: [{ kind: 'p' as const, text: 'Schedule of services.' }, { kind: 'table' as const, rows: [['Services', 'Notes'], [long + last, '']] }, { kind: 'p' as const, text: 'End of schedule.' }] });
    await compare(page, await buildDocx(blocks('The last item is due in thirty days.')), await buildDocx(blocks('The last item is due in sixty days.')));
    const all = await readSheets(page);
    expect(all.length).toBeGreaterThanOrEqual(4);
    expect(all.map((one) => one.words).join('')).toBe(await wordsOf((await download(page, 'static')).bytes));
    // The change is in the last line of the paragraph, pages below where it starts.
    const mark = page.locator('#doc .rl-ins[data-chg]', { hasText: 'sixty' });
    const box = sheets(page).filter({ has: page.locator('.rl-ins[data-chg]', { hasText: 'sixty' }) });
    await expect(box).toHaveCount(1);
    await expectReadable(mark, box);
    await expectReadable(page.locator('#doc').getByText('Item 1: the Supplier').first(), sheets(page).filter({ hasText: 'Item 1: the Supplier' }));
    // Every page is the size of the paper.
    await expect(page.locator('#doc .rl-pagelabel')).toHaveText(all.map((_, index) => `page ${index + 1} of ${all.length}`));
    const heights = await sheets(page).evaluateAll((boxes) => boxes.map((one) => Math.round(one.getBoundingClientRect().height)));
    expect(new Set(heights).size).toBe(1);
  });

  test('no words are cut off at the foot of a page: what cannot be divided between pages gets a page as long as it needs', async ({ page }) => {
    // Cells merged down a table, 90 lines tall: more than a page, and not something the engine cuts.
    const lines = Array.from({ length: 90 }, (_, i) => `Line ${i + 1} of the merged cell.`).join('<br/>');
    await tamper(page, 'rendered', 'html', pagedHtml('td { border: 1px solid black; vertical-align: top }', `<p>Before the table.</p><div><table><tbody><tr><td rowspan="2">${lines}</td><td>a</td></tr><tr><td>b</td></tr></tbody></table></div><p>After the table.</p>`));
    const pair = await buildPair(PAIR_SPECS[0]!);
    await compare(page, pair.original, pair.modified);
    const viewer = page.locator('#doc');
    const box = sheets(page).filter({ hasText: 'Line 90 of the merged cell.' });
    await expect(box).toHaveCount(1);
    const paper = (await sheets(page).first().boundingBox())!;
    const longPage = (await box.boundingBox())!;
    expect(Math.round(paper.height)).toBe(1123);
    expect(longPage.height).toBeGreaterThan(paper.height * 1.4);
    // The first line and the last are both inside the page, and can be read.
    await expectReadable(viewer.getByText('Line 1 of the merged cell.', { exact: false }).first(), box);
    const last = await viewer.evaluate((host) => {
      const walker = document.createTreeWalker(host.shadowRoot!, NodeFilter.SHOW_TEXT);
      let node = walker.nextNode();
      while (node && !node.nodeValue!.includes('Line 90 of the merged cell.')) node = walker.nextNode();
      const range = document.createRange();
      range.selectNodeContents(node!);
      const text = range.getBoundingClientRect();
      const around = node!.parentElement!.closest('.page-box')!.getBoundingClientRect();
      const content = node!.parentElement!.closest('.page-content')!.getBoundingClientRect();
      return { inside: text.bottom <= content.bottom + 1 && text.bottom < around.bottom, height: text.height };
    });
    expect(last.inside).toBe(true);
    expect(last.height).toBeGreaterThan(5);
    // The page says why it is longer, and what follows starts clear of it.
    const label = page.locator('#doc .rl-pagelabel').filter({ hasText: 'longer than the paper' });
    await expect(label).toHaveText(/^page \d+ of \d+ · longer than the paper, so that nothing on it is cut off$/);
    expect((await label.boundingBox())!.y).toBeGreaterThanOrEqual((await box.boundingBox())!.y + longPage.height - 1);
    await expect(viewer.getByText('After the table.')).toBeVisible();
  });
});

test.describe('the PDF', () => {
  test('nothing is sent to the server until the PDF is asked for; then the PDF is checked and downloaded', async ({ page }) => {
    const sent: string[] = [];
    page.on('request', (request) => {
      if (request.method() !== 'GET') sent.push(`${request.method()} ${new URL(request.url()).pathname}`);
    });
    await page.goto('/app');
    // Before a comparison there is nothing to download.
    await expect(page.locator('#section-export')).toBeHidden();
    await expect(page.locator('#download')).toBeDisabled();

    const pair = await buildPair(pairById('several-changes'));
    await compare(page, pair.original, pair.modified);
    await expect(page.locator('#download')).toBeEnabled();
    await expect(page.locator('#download')).toHaveText('Download PDF');
    // The notice is in view, whole, before the button is pressed, even in a short window.
    await page.setViewportSize({ width: 1366, height: 650 });
    await expect(page.locator('.rl-foot')).toBeInViewport({ ratio: 1 });
    await expect(page.locator('.rl-foot').getByText('Compared in your browser. Nothing is uploaded, except to make a PDF, which is deleted at once. No AI is used.')).toBeVisible();
    // The fuller sentence is right under the button, in the same view.
    await openExport(page);
    await expect(page.locator('#download')).toBeInViewport({ ratio: 1 });
    await expect(page.locator('#pdf-note')).toBeInViewport({ ratio: 1 });
    await expect(page.locator('#pdf-note')).toBeVisible();
    await expect(page.locator('#pdf-note')).toContainText('Making a PDF sends the static redline to our server, where it is deleted straight after conversion.');
    await page.keyboard.press('Escape');
    await page.setViewportSize({ width: 1280, height: 720 });
    // The redline is already on the screen as pages, laid out in the browser; switching which pages are shown sends nothing either.
    await expect(sheets(page)).toHaveCount(2);
    await page.getByRole('button', { name: /^changed pages/ }).click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    await closeExport(page);
    await page.getByRole('button', { name: 'all pages' }).click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    // Both Word files: still nothing has left the browser.
    await download(page, 'static');
    await download(page, 'tracked');
    expect(sent).toEqual([]);

    const pdf = await download(page, 'pdf');
    expect(pdf.name).toBe('redline.pdf');
    expect(sent).toEqual(['POST /api/pdf']);
    await expect(page.locator('#pdf-status')).toHaveText('The PDF is ready.');
    await expect(page.locator('#report-pdf li')).toHaveCount(1);
    await expect(page.locator('#report-pdf li[data-check="pdf-complete"]')).toHaveAttribute('data-passed', 'true');
    await expect(page.locator('#report-pdf li[data-check="pdf-complete"]')).toContainText("The PDF holds all of the redline's text");
    await expect(page.locator('#verdict-pdf')).toHaveText('all passed');
    await expect(page.locator('#checks-summary')).toHaveText('16 of 16 checks passed');

    // Making the PDF changes nothing in the viewer: the same pages, and every change still there to step through.
    await expect(sheets(page)).toHaveCount(2);
    await expect(page.locator('#change-counter')).toHaveText(/ \/ 16$/);

    // A second press downloads the same PDF without sending anything again.
    const again = await download(page, 'pdf');
    expect(sent).toEqual(['POST /api/pdf']);
    expect(Buffer.from(again.bytes).equals(Buffer.from(pdf.bytes))).toBe(true);
    // The downloaded PDF passes its check again, outside the browser, against the downloaded static redline.
    const staticRedline = await download(page, 'static');
    expect((await checkPdfComplete({ staticRedline: staticRedline.bytes, pdf: pdf.bytes })).passed).toBe(true);
    // And the check report now covers the PDF too.
    const report = await downloadReport(page);
    expect(report).toContain('Output: PDF of the static redline');
    expect(report).toContain("The PDF holds all of the redline's text: passed");
  });

  // Owner's decision, 2026-12-01: the PDF is a conversion of a redline that passed every check, and is offered whenever
  // the converter returns one. The comparison of the PDF itself is reported as a note and never holds the PDF back.
  test('a PDF that lacks some of the redline\'s text is still offered, with a plain warning and no failed check', async ({ page }) => {
    // The server answers with a PDF that lacks text of the redline (the PDF of another document).
    const other = await buildPair(pairById('moved-paragraph'));
    await initialize();
    const cover = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: 'another time' };
    const otherPdf = await convertToPdf((await makeStaticRedline(await produceTrackedChanges(other.original, other.modified), other.original, cover)).docx);
    await page.route('**/api/pdf', (route) => route.fulfill({ status: 200, contentType: 'application/pdf', body: Buffer.from(otherPdf) }));

    const pair = await buildPair(pairById('one-word-change'));
    await compare(page, pair.original, pair.modified);
    const saved = await download(page, 'pdf');
    expect(saved.name).toBe('redline.pdf');
    expect(Buffer.from(saved.bytes).equals(Buffer.from(otherPdf))).toBe(true);
    await expect(page.locator('#pdf-status')).toHaveText('The PDF is ready. Some text may be missing from it: rely on the Word files where exact wording matters.');
    // A note, not a failure: nothing is marked failed and the count of checks is as it was.
    await expect(page.locator('#group-pdf')).not.toHaveAttribute('hidden', '');
    await expect(page.locator('#report-pdf li')).toHaveCount(1);
    await expect(page.locator('#report-pdf li[data-check="pdf-note"]')).toContainText('Some text of the redline may be missing from this PDF');
    await expect(page.locator('#report-pdf li[data-check="pdf-note"]')).toContainText('rely on the Word files');
    await expect(page.locator('#report-pdf [data-passed="false"]')).toHaveCount(0);
    await expect(page.locator('#verdict-pdf')).toHaveText('text may be missing');
    await expect(page.locator('#checks-summary')).toHaveText('15 of 15 checks passed');
    // The PDF stays on offer.
    await expect(page.locator('#download')).toHaveText('Download PDF');
    await openExport(page);
    await expect(page.locator('#download-menu [data-format="pdf"]')).toBeEnabled();
    await page.keyboard.press('Escape');
    // The check report that can be downloaded says the same.
    const text = await downloadReport(page);
    expect(text).toContain('Output: PDF of the static redline');
    expect(text).toContain('rely on the Word files');
    expect(text).not.toContain('FAILED');
  });

  test('while the PDF is being prepared the button counts the seconds down, and the line under it gives the estimate once', async ({ page }) => {
    // The server takes a few seconds to answer.
    await page.route('**/api/pdf', async (route) => {
      await new Promise((resolve) => setTimeout(resolve, 3500));
      await route.continue();
    });
    const pair = await buildPair(pairById('one-word-change'));
    await compare(page, pair.original, pair.modified);
    const downloaded = page.waitForEvent('download', { timeout: 90_000 });
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toHaveText('Preparing the PDF: about 6 seconds.');
    await expect(page.locator('#pdf-status')).toBeVisible();
    await expect(page.locator('#download-label')).toHaveText('Preparing PDF · 6s');
    await expect(page.locator('#download-label')).toHaveText('Preparing PDF · 4s', { timeout: 10_000 });
    // The estimate is announced once; the line itself does not change every second.
    await expect(page.locator('#pdf-status')).toHaveText('Preparing the PDF: about 6 seconds.');
    expect((await downloaded).suggestedFilename()).toBe('redline.pdf');
    await expect(page.locator('#pdf-status')).toHaveText('The PDF is ready.');
    await expect(page.locator('#download-label')).toHaveText('Download PDF');
  });

  test('a PDF that takes longer than the estimate: the button says "almost done", then the page says the converter may be starting up', async ({ page }) => {
    await page.clock.install();
    let release: () => void = () => {};
    await page.route('**/api/pdf', async (route) => {
      await new Promise<void>((resolve) => (release = resolve));
      await route.continue();
    });
    const pair = await buildPair(pairById('one-word-change'));
    await compare(page, pair.original, pair.modified);
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#download-label')).toHaveText('Preparing PDF · 6s');
    await page.clock.runFor(7000);
    await expect(page.locator('#download-label')).toHaveText('Preparing PDF · almost done');
    await expect(page.locator('#pdf-status')).toHaveText('Preparing the PDF: about 6 seconds.');
    await page.clock.runFor(7000);
    await expect(page.locator('#pdf-status')).toHaveText('Preparing the PDF. This is taking longer than usual: the converter may be starting up after a quiet spell.');
    release();
    await page.clock.runFor(1000);
    await expect(page.locator('#pdf-status')).toHaveText('The PDF is ready.', { timeout: 60_000 });
  });

  test('a reply from the server that is not a PDF is not offered as one', async ({ page }) => {
    await page.route('**/api/pdf', (route) => route.fulfill({ status: 200, contentType: 'application/pdf', body: 'not a pdf at all' }));
    let downloads = 0;
    page.on('download', () => downloads++);
    const pair = await buildPair(pairById('one-word-change'));
    await compare(page, pair.original, pair.modified);
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toHaveText('The PDF could not be made. (The converter did not return a PDF.) You can try again.');
    await expect(page.locator('#group-pdf')).toBeHidden();
    expect(downloads).toBe(0);
  });

  test('when the server cannot convert, the page says so plainly, offers no PDF, and lets the user try again', async ({ page }) => {
    await page.route('**/api/pdf', (route) => route.fulfill({ status: 422, contentType: 'text/plain', body: 'The document could not be converted to PDF.' }));
    let downloads = 0;
    page.on('download', () => downloads++);
    const pair = await buildPair(pairById('one-word-change'));
    await compare(page, pair.original, pair.modified);
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toHaveText('The PDF could not be made. (The document could not be converted to PDF.) You can try again.');
    await expect(page.locator('#pdf-status')).toBeVisible();
    // Nothing came back to check, so the checks are as they were.
    await expect(page.locator('#checks-summary')).toHaveText('15 of 15 checks passed');
    await expect(page.locator('#group-pdf')).toBeHidden();
    expect(downloads).toBe(0);
    // Trying again, with the server working: the PDF is made, checked and downloaded.
    await page.unroute('**/api/pdf');
    await expect(page.locator('#download')).toHaveText('Download PDF');
    expect((await download(page, 'pdf')).name).toBe('redline.pdf');
    await expect(page.locator('#verdict-pdf')).toHaveText('all passed');
  });

  test('no PDF can be asked for when the static redline itself was withheld', async ({ page }) => {
    const brokenCase = BROKEN_STATIC_CASES.find((c) => c.id === 'static-leftover-tracked-change')!;
    const pair = await buildPair(pairById(brokenCase.pairId));
    await initialize();
    const files = await unzip((await makeStaticRedline(await produceTrackedChanges(pair.original, pair.modified), pair.original, { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: 'x' })).docx);
    brokenCase.damage(files);
    await tamper(page, 'static-made', 'staticRedline', await zip(files));
    let asked = false;
    await page.route('**/api/pdf', (route) => {
      asked = true;
      return route.abort();
    });
    await compare(page, pair.original, pair.modified, 'withheld');
    await expect(page.locator('#download-menu [data-format="pdf"]')).toBeDisabled();
    await expect(page.locator('#download-menu [data-format="static"]')).toBeDisabled();
    // The button offers the one file that passed, and pressing it asks the server for nothing.
    await expect(page.locator('#download')).toHaveText('Download Word, tracked');
    expect((await download(page, 'tracked')).name).toBe('redline-tracked-changes.docx');
    expect(asked).toBe(false);
  });
});

test('the Producer and the Checker each run in their own Web Worker, not on the page', async ({ page }) => {
  const wasmRequests: string[] = [];
  page.on('request', (req) => {
    if (req.url().includes('/wasm/')) wasmRequests.push(req.url());
  });
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  const loadedRust = (): boolean =>
    performance.getEntriesByType('resource').some((entry) => entry.name.includes('/docx-wasm/') && entry.name.endsWith('.wasm'));
  const loadedDotnet = (): boolean =>
    performance.getEntriesByType('resource').some((entry) => entry.name.includes('/wasm/_framework/') && entry.name.endsWith('.wasm'));
  const workers = page.workers();
  expect(workers).toHaveLength(2);
  const compareWorker = workers.find((w) => w.url().includes('compare.worker'));
  const checkerWorker = workers.find((w) => w.url().includes('checker.worker'));
  expect(compareWorker).toBeDefined();
  expect(checkerWorker).toBeDefined();
  expect(await compareWorker!.evaluate(loadedRust)).toBe(true);
  // On a normal comparison, the .NET docxodus runtime is never fetched.
  expect(await compareWorker!.evaluate(loadedDotnet)).toBe(false);
  expect(wasmRequests).toEqual([]);
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-engine', 'rust');
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-checked', 'passed');
  await expect(page.locator('#viewer-warning')).toBeHidden();
  // The Checker never loads either engine; nor does the page's own thread.
  expect(await checkerWorker!.evaluate(loadedRust)).toBe(false);
  expect(await checkerWorker!.evaluate(loadedDotnet)).toBe(false);
  expect(await page.evaluate(loadedRust)).toBe(false);
  expect(await page.evaluate(loadedDotnet)).toBe(false);
});

test('forced Rust failure lazily loads docxodus and still produces a checked redline', async ({ page }) => {
  const wasmRequests: string[] = [];
  page.on('request', (req) => {
    if (req.url().includes('/wasm/_framework/')) wasmRequests.push(req.url());
  });
  await page.route('**/docx-wasm/**', (route) => route.abort());
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  expect(wasmRequests.length).toBeGreaterThan(0);
  await expect(page.locator('#status')).toHaveAttribute('data-used-fallback', 'true');
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-engine', 'docxodus');
  await expect(page.locator('#report-tracked li[data-passed="true"]')).toHaveCount(6);
  await expect(page.locator('#report-static li[data-passed="true"]')).toHaveCount(9);
});

test('Item 20: crashed viewer check keeps finished Rust pages visible with warning and zero /wasm/ requests', async ({ page }) => {
  const wasmRequests: string[] = [];
  page.on('request', (req) => {
    if (req.url().includes('/wasm/')) wasmRequests.push(req.url());
  });
  await page.addInitScript(() => {
    const orig = Worker.prototype.postMessage;
    Worker.prototype.postMessage = function (this: Worker, msg: unknown, ...rest: unknown[]) {
      if (msg && typeof msg === 'object' && (msg as { type?: string }).type === 'check-viewer') {
        const id = (msg as { id?: number }).id;
        queueMicrotask(() => {
          this.dispatchEvent(new MessageEvent('message', { data: { type: 'check-crashed', id, message: 'simulated viewer check crash' } }));
        });
        return;
      }
      return (orig as (this: Worker, m: unknown, ...r: unknown[]) => void).call(this, msg, ...rest);
    };
  });
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-engine', 'rust');
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-checked', 'warn');
  await expect(page.locator('#viewer-warning')).toBeVisible();
  const pageCount = await page.locator('#doc').evaluate((host) => host.shadowRoot?.querySelectorAll('.page-box').length ?? 0);
  expect(pageCount).toBeGreaterThanOrEqual(2);
  expect(wasmRequests).toEqual([]);
});

test('Item 20: failed docxodus fallback redraws Rust pages so DOM and stop counter never mix engines', async ({ page }) => {
  await page.addInitScript(() => {
    const orig = Worker.prototype.postMessage;
    Worker.prototype.postMessage = function (this: Worker, msg: unknown, ...rest: unknown[]) {
      if (msg && typeof msg === 'object') {
        const m = msg as { type?: string; id?: number; engine?: string };
        if (m.type === 'check-viewer') {
          queueMicrotask(() => {
            this.dispatchEvent(new MessageEvent('message', {
              data: {
                type: 'checked',
                id: m.id,
                report: { output: 'viewer', passed: false, checks: [{ id: 'viewer-complete', title: 'Viewer check', passed: false, failure: { message: 'simulated mismatch' } }] },
              },
            }));
          });
          return;
        }
        if (m.type === 'render-html' && m.engine === 'docxodus') {
          queueMicrotask(() => {
            this.dispatchEvent(new MessageEvent('message', {
              data: { type: 'rendered', id: m.id, html: '<div>broken fallback without pagination staging</div>' },
            }));
          });
          return;
        }
      }
      return (orig as (this: Worker, m: unknown, ...r: unknown[]) => void).call(this, msg, ...rest);
    };
  });
  const pair = await buildPair(PAIR_SPECS[0]!);
  await compare(page, pair.original, pair.modified);
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-engine', 'rust');
  await expect(page.locator('#status')).toHaveAttribute('data-viewer-checked', 'warn');
  await expect(page.locator('#viewer-warning')).toBeVisible();
  const pageCount = await page.locator('#doc').evaluate((host) => host.shadowRoot?.querySelectorAll('.page-box').length ?? 0);
  expect(pageCount).toBeGreaterThanOrEqual(2);
  await expect(page.locator('#change-counter')).toContainText('/');
});

test.describe('refusals, in plain English, under the slot the file was added to', { tag: '@browser-only' }, () => {
  const refuse = async (page: Page, original: { name: string; buffer: Buffer }, expected: RegExp): Promise<void> => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    await page.goto('/app');
    await page.locator('#modified').setInputFiles({ name: 'modified.docx', mimeType: DOCX_MIME, buffer: Buffer.from(pair.modified) });
    await page.locator('#original').setInputFiles({ name: original.name, mimeType: 'application/octet-stream', buffer: original.buffer });
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'refused');
    await expect(page.locator('#error-original')).toBeVisible();
    await expect(page.locator('#error-original')).toHaveText(expected);
    await expect(page.locator('#error-original')).toHaveCSS('color', 'rgb(238, 154, 163)');
    // The file is not kept, so nothing can be created from it.
    await expect(page.locator('#pick-original')).toBeVisible();
    await expect(page.locator('#file-original')).toBeHidden();
    await expect(page.locator('#create')).toBeDisabled();
    await expect(page.locator('#section-export')).toBeHidden();
    await expect(page.locator('#error-modified')).toBeHidden();
    // A good file in its place clears the message.
    await page.locator('#original').setInputFiles({ name: 'original.docx', mimeType: DOCX_MIME, buffer: Buffer.from(pair.original) });
    await expect(page.locator('#error-original')).toBeHidden();
    await expect(page.locator('#create')).toBeEnabled();
  };

  test('an old .doc file', async ({ page }) => {
    await refuse(page, { name: 'contract.doc', buffer: Buffer.from('old word file') }, /old-format Word file \(\.doc\).*save it as a Word Document \(\.docx\)/);
  });
  test('a file that is not a Word or PDF document', async ({ page }) => {
    await refuse(page, { name: 'notes.txt', buffer: Buffer.from('plain text notes') }, /is not a Word or PDF document\. Only \.docx and \.pdf files can be compared\./);
  });
  test('a file over 25 MB', async ({ page }) => {
    await refuse(page, { name: 'huge.docx', buffer: Buffer.alloc(25 * 1024 * 1024 + 1) }, /larger than 25 MB/);
  });
  test('a .docx that is not really one', async ({ page }) => {
    await refuse(page, { name: 'fake.docx', buffer: Buffer.from('this is not a docx file') }, /could not be read as a Word document/);
  });
  test('a file dropped onto a slot is checked the same way, and a good one is taken', async ({ page }) => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    await page.goto('/app');
    const drop = async (name: string, bytes: Uint8Array | Buffer): Promise<void> => {
      const data = await page.evaluateHandle(
        ({ name, base64 }) => {
          const transfer = new DataTransfer();
          transfer.items.add(new File([Uint8Array.from(atob(base64), (c) => c.charCodeAt(0))], name));
          return transfer;
        },
        { name, base64: Buffer.from(bytes).toString('base64') },
      );
      await page.locator('#slot-modified').dispatchEvent('dragover', { dataTransfer: data });
      await expect(page.locator('#slot-modified')).toHaveClass(/over/);
      await page.locator('#slot-modified').dispatchEvent('drop', { dataTransfer: data });
    };
    await drop('notes.txt', Buffer.from('plain text'));
    await expect(page.locator('#error-modified')).toHaveText(/is not a Word or PDF document/);
    await drop('Later draft.docx', pair.modified);
    await expect(page.locator('#name-modified')).toHaveText('Later draft');
    await expect(page.locator('#error-modified')).toBeHidden();
  });
});

test.describe('an upload that already contains tracked changes is compared as if they had been accepted', { tag: '@browser-only' }, () => {
  const NOTICE = {
    original: 'The original already contained tracked changes. It was compared as if they had all been accepted.',
    modified: 'The modified document already contained tracked changes. It was compared as if they had all been accepted.',
    both: 'Both documents already contained tracked changes. They were compared as if those had all been accepted.',
  };

  test('as the original, as the modified document and as both: a notice, both Word files pass, and the cover page says so', async ({ page }) => {
    const pair = await buildPair(pairById('several-changes'));
    await initialize();
    const withChanges = await produceTrackedChanges(pair.original, pair.modified); // reads as the modified document
    for (const [original, modified, which] of [[withChanges, pair.original, 'original'], [pair.original, withChanges, 'modified'], [withChanges, withChanges, 'both']] as const) {
      await compare(page, original, modified);
      await expect(page.locator('#tracked-notice')).toBeVisible();
      await expect(page.locator('#tracked-notice')).toHaveText(NOTICE[which]);
      await expect(page.locator('#verdict-tracked')).toHaveText('all passed');
      await expect(page.locator('#verdict-static')).toHaveText('all passed');
      const staticRedline = await download(page, 'static');
      const tracked = await download(page, 'tracked');
      // Checked again outside the browser, against the uploads as uploaded.
      expect((await checkTrackedChanges({ original, modified, output: tracked.bytes })).passed).toBe(true);
      const xml = new TextDecoder().decode((await unzip(staticRedline.bytes)).get('word/document.xml')!);
      expect(xml).toContain(which === 'both' ? 'Note: both documents contained tracked changes.' : `Note: the ${which === 'original' ? 'original' : 'modified document'} contained tracked changes.`);
      // The check report the user can keep says how the upload was read.
      expect(await downloadReport(page)).toContain('contained tracked changes of its own; it was read as if they had all been accepted.');
      // The viewer shows the cover page with the note.
      await expect(page.locator('#doc').getByText('contained tracked changes', { exact: false }).first()).toBeVisible();
    }
  });

  test('an ordinary comparison shows no such notice, and a new comparison clears an earlier one', async ({ page }) => {
    const pair = await buildPair(pairById('several-changes'));
    await initialize();
    const withChanges = await produceTrackedChanges(pair.original, pair.modified);
    await compare(page, withChanges, pair.original);
    await expect(page.locator('#tracked-notice')).toBeVisible();
    await compare(page, pair.original, pair.modified);
    await expect(page.locator('#tracked-notice')).toBeHidden();
    await expect(page.locator('#verdict-static')).toHaveText('all passed');
  });
});

test.describe('the PDF of the changed pages only', () => {
  const clause = (n: number, days = 'thirty'): string => `Clause ${n}. The Supplier shall deliver the services described in schedule ${n} within ${days} Business Days of the request, and the Customer shall pay for them within ${days} days of the invoice for schedule ${n}.`;
  const contract = (changed: number[]) => buildDocx({ blocks: Array.from({ length: 300 }, (_, i) => ({ kind: 'p' as const, text: clause(i + 1, changed.includes(i + 1) ? 'sixty' : 'thirty') })) });
  const textOfPage = (reading: Awaited<ReturnType<typeof readPdf>>, n: number): string => reading.chars.filter((char) => char.page === n).map((char) => char.c).join('');

  test('three changes in a long contract: the cover page and the three pages they are on, cut in the browser from the PDF, checked, and downloaded', async ({ page }) => {
    const errors = watchForErrors(page);
    const sent: string[] = [];
    page.on('request', (request) => {
      if (request.method() !== 'GET') sent.push(`${request.method()} ${new URL(request.url()).pathname}`);
    });
    await compare(page, await contract([]), await contract([4, 150, 300]));
    await openExport(page);
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeEnabled();
    await expect(page.locator('#pdf-note')).toContainText('The changed-pages PDF is cut from that PDF in your browser.');
    await page.keyboard.press('Escape');
    expect(sent).toEqual([]);

    const changed = await download(page, 'pdf-changed');
    expect(changed.name).toBe('redline-changed-pages.pdf');
    await expect(page.locator('#download')).toHaveText('Download PDF, changed pages');
    // The one thing sent is the static redline, to make the PDF the pages are cut from. The cutting sends nothing.
    expect(sent).toEqual(['POST /api/pdf']);
    await expect(page.locator('#pdf-status')).toHaveText(/^The PDF of the changed pages is ready: 4 of the PDF's \d\d pages\.$/);

    // Its checks are listed with the others, and both passed.
    await openExport(page);
    await page.locator('#checks-toggle').click();
    await expect(page.locator('#group-changed')).toBeVisible();
    await expect(page.locator('#heading-changed')).toHaveText('pdf · changed pages');
    await expect(page.locator('#report-changed li')).toHaveCount(2);
    await expect(page.locator('#report-changed li[data-check="changed-pages-kept"]')).toHaveAttribute('data-passed', 'true');
    await expect(page.locator('#report-changed li[data-check="changed-pages-kept"]')).toContainText('Every page of the PDF on which a change is marked is in the changed-pages PDF');
    await expect(page.locator('#report-changed li[data-check="changed-pages-true"]')).toHaveAttribute('data-passed', 'true');
    await expect(page.locator('#verdict-changed')).toHaveText('all passed');
    await expect(page.locator('#checks-summary')).toHaveText('18 of 18 checks passed');

    // The full PDF was made on the way, and is downloaded without anything being sent again; so is a second copy of the changed pages.
    const full = await download(page, 'pdf');
    const again = await download(page, 'pdf-changed');
    expect(sent).toEqual(['POST /api/pdf']);
    expect(Buffer.from(again.bytes).equals(Buffer.from(changed.bytes))).toBe(true);

    // What was downloaded: four pages of the full PDF's many, each changed clause on its own page, and the first page says which.
    const [whole, cut] = [await readPdf(full.bytes), await readPdf(changed.bytes)];
    expect(whole.pages).toBeGreaterThan(10);
    expect(cut.pages).toBe(4);
    expect(textOfPage(cut, 1)).toMatch(new RegExp(`Changedpagesonly:thisfileholdspages1,2,\\d+,${whole.pages}ofthe${whole.pages}pagesofthefullredline\\.$`));
    expect(textOfPage(cut, 2)).toContain('Clause4.');
    expect(textOfPage(cut, 3)).toContain('Clause150.');
    expect(textOfPage(cut, 4)).toContain('Clause300.');
    expect(textOfPage(cut, 4)).toBe(textOfPage(whole, whole.pages));
    expect(changed.bytes.length).toBeLessThan(full.bytes.length);
    // The downloaded file passes its checks again, outside the browser, against the downloaded static redline and PDF.
    const staticRedline = await download(page, 'static');
    expect((await checkChangedPages({ staticRedline: staticRedline.bytes, pdf: full.bytes, changedPages: changed.bytes })).passed).toBe(true);
    // And the check report that can be kept covers it.
    const report = await downloadReport(page);
    expect(report).toContain('Output: PDF of the changed pages only\nOverall: all checks passed');
    expect(report).toContain('Every page of the PDF on which a change is marked is in the changed-pages PDF (for a change in a header or footer: the first page it appears on): passed');
    expect(errors).toEqual([]);
  });

  test('a changed-pages PDF that leaves a changed page out is withheld; the full PDF stays on offer', async ({ page }) => {
    // What comes back from the cutting will be replaced, once the PDF is known, by a file made here by hand.
    const swap = await swapLater(page, 'changed-pages-made', 'pdf');
    await compare(page, await contract([]), await contract([4, 150, 300]));
    const full = (await download(page, 'pdf')).bytes;
    await expect(page.locator('#pdf-status')).toHaveText('The PDF is ready.');
    const marked = markedPages(await readPdf(full), { inserted: '0000FF', deleted: 'FF0000' }).pages;
    expect(marked.length).toBe(3);
    const total = (await readPdf(full)).pages;
    // The file lacks the page of clause 150, and its first page says truly what it holds.
    const kept = [1, marked[0]!, marked[2]!];
    await swap(await extractOf(full, kept, { text: `Changed pages only: this file holds pages ${kept.join(', ')} of the ${total} pages of the full redline.`, y: 400 }));

    let downloads = 0;
    page.on('download', () => downloads++);
    await pickFormat(page, 'pdf-changed');
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toHaveText('The PDF of the changed pages was withheld, because a check on it failed (see the checks). The full PDF is still offered.');
    await expect(page.locator('#pdf-status')).toBeVisible();
    expect(downloads).toBe(0);
    // The checks open by themselves and say which page is missing.
    await expect(page.locator('#rl-checklist')).toBeVisible();
    const keptCheck = page.locator('#report-changed li[data-check="changed-pages-kept"]');
    await expect(keptCheck).toHaveAttribute('data-passed', 'false');
    await expect(keptCheck.locator('.failure')).toContainText(`Page ${marked[1]} of the PDF holds a marked change and is not in the changed-pages PDF.`);
    await expect(page.locator('#report-changed li[data-check="changed-pages-true"]')).toHaveAttribute('data-passed', 'true');
    await expect(page.locator('#verdict-changed')).toHaveText('1 failed');
    await expect(page.locator('#checks-summary')).toHaveText('17 of 18 checks passed');
    // It is no longer offered, and pressing again makes and downloads nothing.
    await openExport(page);
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeDisabled();
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toContainText('Not offered: a check failed');
    await page.keyboard.press('Escape');
    await expect(page.locator('#download')).not.toHaveAttribute('data-format', 'pdf-changed');
    // The full PDF and both Word files are still there.
    expect(Buffer.from((await download(page, 'pdf')).bytes).equals(Buffer.from(full))).toBe(true);
    await download(page, 'static');
    await download(page, 'tracked');
    expect(await downloadReport(page)).toContain('Output: PDF of the changed pages only\nOverall: FAILED - this output was withheld');
  });

  test('where text may be missing from the PDF, the changed-pages PDF is not offered: a change in missing text would mark no page', async ({ page }) => {
    // The server's PDF here is one drawn for the test: it has marked pages, but not the words of the redline.
    const full = await buildRedlinePdf(BROKEN_SOURCE_PAGES);
    await page.route('**/api/pdf', (route) => route.fulfill({ status: 200, contentType: 'application/pdf', body: Buffer.from(full) }));
    const pair = await buildPair(pairById('several-changes'));
    await compare(page, pair.original, pair.modified);
    let downloads = 0;
    page.on('download', () => downloads++);
    await pickFormat(page, 'pdf-changed');
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toHaveText('The PDF of the changed pages is not offered, because some text may be missing from the PDF: the page of a change in that text could then be left out. The full PDF and the Word files are still offered.');
    await expect(page.locator('#pdf-status')).toBeVisible();
    expect(downloads).toBe(0);
    // Nothing was cut or checked; the note about the full PDF stands.
    await expect(page.locator('#group-changed')).toBeHidden();
    await openExport(page);
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeDisabled();
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toContainText('Not offered: text may be missing from the PDF');
    await expect(page.locator('#download-menu [data-format="pdf"]')).toBeEnabled();
    await page.keyboard.press('Escape');
    await expect(page.locator('#download')).not.toHaveAttribute('data-format', 'pdf-changed');
    expect(Buffer.from((await download(page, 'pdf')).bytes).equals(Buffer.from(full))).toBe(true);
    expect(await downloadReport(page)).toContain('Some text of the redline may be missing from this PDF.');
  });

  test('a clause divided in two with no word changed: a shaded note says so, one can step to it, and its page is a changed page in the viewer and in the PDF', async ({ page }) => {
    const errors = watchForErrors(page);
    // Clause 150 of 300 becomes two paragraphs; every word stays as it was (the blank between the halves stays with the first).
    const [first, second] = [`${clause(150).split(', and ')[0]!}, `, `and ${clause(150).split(', and ')[1]!}`];
    const blocks = (divided: boolean) => Array.from({ length: 300 }, (_, i) => i + 1).flatMap((n) => (n === 150 && divided ? [first, second] : [clause(n)]).map((text) => ({ kind: 'p' as const, text })));
    await compare(page, await buildDocx({ blocks: blocks(false) }), await buildDocx({ blocks: blocks(true) }));

    // The viewer: the one change is the note, at the end of the first half, on the shading of a formatting change.
    // Nothing is marked as inserted or deleted.
    await expect(page.locator('#changes-total')).toHaveText('1');
    // (The legend on the cover page shows a note as well: it says more, and is not a change one steps to.)
    const sign = page.locator('#doc .rl-fmt', { hasText: /^¶ break added$/ });
    await expect(sign).toHaveCount(1);
    await expect(sign).toHaveText('¶ break added');
    expect(await sign.evaluate((element) => element.closest('p')?.textContent ?? '')).toBe(`${first}¶ break added`);
    expect(await sign.evaluate((element) => element.closest('p')!.querySelectorAll('.rl-ins, .rl-del').length)).toBe(0);
    await closeExport(page);
    await page.getByRole('button', { name: 'Next change' }).click();
    await expect(page.locator('#change-counter')).toHaveText('1 / 1');
    await expect(sign).toBeInViewport();
    // Changed pages only: the cover page and the page of the note.
    await page.getByRole('button', { name: /^changed pages/ }).click();
    await expect(page.locator('#viewer-busy')).toBeHidden();
    const shown = await readSheets(page);
    expect(shown.filter((sheet) => sheet.shown).length).toBe(2);
    expect(shown.filter((sheet) => sheet.shown)[1]!.words).toContain('¶breakadded');
    await expect(sign).toBeVisible();

    // The PDF of the changed pages: the cover page and the one page on which the note is printed.
    const file = await download(page, 'pdf-changed');
    await expect(page.locator('#pdf-status')).toHaveText(/^The PDF of the changed pages is ready: 2 of the PDF's \d+ pages\.$/);
    const extract = await readPdf(file.bytes);
    expect(extract.pages).toBe(2);
    const kept = extract.chars.filter((char) => char.page === 2).map((char) => char.c).join('');
    expect(kept.replace(/\s+/g, '')).toContain('¶breakadded');
    expect(kept.replace(/\s+/g, '')).toContain(first.replace(/\s+/g, ''));
    await openExport(page);
    await page.locator('#checks-toggle').click();
    await expect(page.locator('#rl-checklist [data-passed="false"]')).toHaveCount(0);
    expect(errors).toEqual([]);
  });

  test('a change that draws no mark (a page break added, and nothing else): no page is marked, and the page says there is nothing to cut', async ({ page }) => {
    const original = await buildDocx({ blocks: Array.from({ length: 7 }, (_, i) => ({ kind: 'p' as const, text: `Clause ${i + 1}. Nothing in this clause changes.` })) });
    // The same document with a page break typed in front of clause 7: a change, counted, that prints nothing.
    const files = await unzip(original);
    const xml = new TextDecoder().decode(files.get('word/document.xml')!);
    const at = xml.lastIndexOf('<w:r>', xml.indexOf('Clause 7.'));
    files.set('word/document.xml', new TextEncoder().encode(`${xml.slice(0, at)}<w:r><w:br w:type="page"/></w:r>${xml.slice(at)}`));
    await compare(page, original, await zip(files));
    await expect(page.locator('#changes-total')).toHaveText('1');
    let downloads = 0;
    page.on('download', () => downloads++);
    await pickFormat(page, 'pdf-changed');
    await openExport(page);
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toHaveText('No page of the PDF has a change marked on it, so there is no changed-pages PDF to make. The full PDF is still offered.', { timeout: 90_000 });
    await expect(page.locator('#pdf-status')).toBeVisible();
    expect(downloads).toBe(0);
    // Not a failed check: nothing is marked failed, and no group of checks is added for a file that was not made.
    await expect(page.locator('#group-changed')).toBeHidden();
    await expect(page.locator('#rl-checklist [data-passed="false"]')).toHaveCount(0);
    await openExport(page);
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeDisabled();
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toContainText('Not offered: no page has a change marked on it');
    await expect(page.locator('#download-menu [data-format="pdf"]')).toBeEnabled();
  });

  test('a new comparison starts afresh: the changed pages of the one before are gone', async ({ page }) => {
    const pair = await buildPair(pairById('several-changes'));
    await compare(page, pair.original, pair.modified);
    await download(page, 'pdf-changed');
    await expect(page.locator('#pdf-status')).toHaveText("The PDF of the changed pages is ready: 2 of the PDF's 2 pages.");
    await openExport(page);
    await page.locator('#checks-toggle').click();
    await expect(page.locator('#group-changed')).toBeVisible();
    await closeExport(page);
    await page.locator('#create-again').click();
    await expect(page.locator('#loading')).toBeVisible();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
    await expect(page.locator('#checks-summary')).toHaveText('15 of 15 checks passed');
    await openExport(page);
    await page.locator('#checks-toggle').click();
    await expect(page.locator('#group-changed')).toBeHidden();
    await expect(page.locator('#report-changed li')).toHaveCount(0);
    // The remembered format is still the changed pages; it is made again for the new comparison.
    await expect(page.locator('#download')).toHaveText('Download PDF, changed pages');
    await download(page, 'pdf-changed');
    await openExport(page);
    await expect(page.locator('#group-changed')).toBeVisible();
  });
});

/**
 * Like `tamper`, below, for a replacement that is not known until the page has done some work (a file made from
 * the PDF the page was given, say). Call it before the page loads; give the replacement to the function it returns.
 */
async function swapLater(page: Page, messageType: 'changed-pages-made', field: 'pdf'): Promise<(replacement: Uint8Array) => Promise<void>> {
  await page.addInitScript(
    ({ messageType, field }) => {
      const RealWorker = window.Worker;
      window.Worker = class extends RealWorker {
        constructor(url: string | URL, options?: WorkerOptions) {
          super(url, options);
          if (options?.name !== 'redline-compare') return;
          this.addEventListener('message', (event: MessageEvent) => {
            const base64 = (window as unknown as { swapWith?: string }).swapWith;
            if (event.data?.type !== messageType || !base64) return;
            const binary = atob(base64);
            const bytes = new Uint8Array(binary.length);
            for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
            event.data[field] = bytes.buffer;
          });
        }
      };
    },
    { messageType, field },
  );
  return (replacement) => page.evaluate((base64) => void ((window as unknown as { swapWith?: string }).swapWith = base64), Buffer.from(replacement).toString('base64'));
}

/**
 * Swap one of the Producer's genuine outputs for a damaged one on its way from
 * the Producer's worker to the page. Done entirely from the test, by wrapping
 * the browser's Worker class before the page loads; the product has no switch
 * for it.
 */
async function tamper(page: Page, messageType: 'compared' | 'static-made' | 'rendered' | 'changed-pages-made', field: 'trackedChanges' | 'staticRedline' | 'html' | 'pdf', replacement: Uint8Array | string): Promise<void> {
  await page.addInitScript(
    ({ base64, text, messageType, field }) => {
      const RealWorker = window.Worker;
      window.Worker = class extends RealWorker {
        constructor(url: string | URL, options?: WorkerOptions) {
          super(url, options);
          if (options?.name !== 'redline-compare') return;
          this.addEventListener('message', (event: MessageEvent) => {
            if (event.data?.type !== messageType) return;
            if (text !== undefined) {
              event.data[field] = text;
              return;
            }
            const binary = atob(base64);
            const bytes = new Uint8Array(binary.length);
            for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
            event.data[field] = bytes.buffer;
          });
        }
      };
    },
    { base64: typeof replacement === 'string' ? '' : Buffer.from(replacement).toString('base64'), text: typeof replacement === 'string' ? replacement : undefined, messageType, field },
  );
}

for (const caseId of ['dropped-word', 'changed-digit-in-insertion', 'broken-comment-anchor', 'not-a-word-file']) {
  const brokenCase = BROKEN_CASES.find((c) => c.id === caseId)!;
  test(`a broken tracked-changes file is withheld: ${caseId}`, async ({ page }) => {
    const pair = await buildPair(pairById(brokenCase.pairId));
    await initialize();
    await tamper(page, 'compared', 'trackedChanges', await breakOutput(await produceTrackedChanges(pair.original, pair.modified), brokenCase));
    await compare(page, pair.original, pair.modified, 'withheld');

    for (const check of CHECKS_FOR['tracked-changes']) {
      const item = page.locator(`#report-tracked li[data-check="${check}"]`);
      const shouldFail = expectedFailures(brokenCase).includes(check);
      await expect(item).toHaveAttribute('data-passed', String(!shouldFail));
      if (shouldFail) await expect(item.locator('.failure')).not.toBeEmpty();
    }
    // The summary turns red and counts what passed (the static redline is made from the same damaged file, so its checks may fail too).
    const failed = await page.locator('#report-tracked li[data-passed="false"]').count();
    expect(failed).toBeGreaterThanOrEqual(expectedFailures(brokenCase).length);
    const passedInAll = await page.locator('#rl-checklist li[data-passed="true"]').count();
    await expect(page.locator('#checks-summary')).toHaveText(`${passedInAll} of 15 checks passed`);
    await expect(page.locator('#checks-summary')).toHaveCSS('color', 'rgb(238, 154, 163)');
    await expect(page.locator('#verdict-tracked')).toHaveText(`${failed} failed`);
    await expect(page.locator('#verdict-tracked')).toHaveCSS('color', 'rgb(238, 154, 163)');
    await openExport(page);
    await page.locator('#checks-toggle').click();
    await expect(page.locator('#report-tracked li[data-passed="false"]').first().getByRole('img', { name: 'Failed' })).toBeVisible();
    // The page says so in plain sight, beside the downloads.
    await expect(page.locator('#withheld-note')).toBeVisible();
    await expect(page.locator('#withheld-note')).toHaveText(/did not pass its checks.*has been withheld\. See the checks\./);
    // Not offered: the row is greyed out and cannot be chosen, and the button downloads something else.
    await openExport(page);
    const item = page.locator('#download-menu [data-format="tracked"]');
    await expect(item).toBeDisabled();
    await expect(item).toContainText('Not offered: a check failed');
    await item.click({ force: true });
    await page.keyboard.press('Escape');
    await expect(page.locator('#download')).not.toHaveAttribute('data-format', 'tracked');
    expect(await downloadReport(page)).toContain('FAILED - this output was withheld');
  });
}

test('a remembered format that is withheld is not downloaded: the button falls back to one that passed', async ({ page }) => {
  const brokenCase = BROKEN_CASES.find((c) => c.id === 'dropped-word')!;
  const pair = await buildPair(pairById(brokenCase.pairId));
  await initialize();
  await page.addInitScript(() => localStorage.setItem('redline.format', 'tracked'));
  await tamper(page, 'compared', 'trackedChanges', await breakOutput(await produceTrackedChanges(pair.original, pair.modified), brokenCase));
  await compare(page, pair.original, pair.modified, 'withheld');
  await expect(page.locator('#download-menu [data-format="tracked"]')).toBeDisabled();
  await expect(page.locator('#download')).not.toHaveAttribute('data-format', 'tracked');
  // Whatever the button now offers passed its checks; if nothing did, the button is switched off.
  let downloads = 0;
  page.on('download', () => downloads++);
  const offered = await page.locator('#download').getAttribute('data-format');
  if (offered) await expect(page.locator(`#download-menu [data-format="${offered}"]`)).toBeEnabled();
  else {
    await expect(page.locator('#download')).toBeDisabled();
    await openExport(page);
    await page.locator('#download').click({ force: true });
    for (const format of ['pdf', 'pdf-changed', 'static', 'tracked']) await expect(page.locator(`#download-menu [data-format="${format}"]`)).toBeDisabled();
    expect(downloads).toBe(0);
  }
});

for (const caseId of ['static-dropped-word', 'static-wrong-cover-count', 'static-leftover-tracked-change', 'static-format-change-not-shaded', 'static-old-number-wrong']) {
  const brokenCase = BROKEN_STATIC_CASES.find((c) => c.id === caseId)!;
  test(`a broken static redline is withheld and not shown: ${caseId}`, async ({ page }) => {
    const pair = await buildPair(pairById(brokenCase.pairId));
    await initialize();
    // The page prints its own clock time on the cover page; freeze the clock so the damaged file's cover matches.
    await page.clock.setFixedTime(new Date('2026-11-23T14:05:00'));
    const comparedAt = await page.evaluate(() => 0).then(() => '23 November 2026 at 14:05');
    const offsetMinutes = -new Date('2026-11-23T14:05:00').getTimezoneOffset();
    const two = (n: number): string => String(n).padStart(2, '0');
    const zone = `UTC${offsetMinutes < 0 ? '-' : '+'}${two(Math.floor(Math.abs(offsetMinutes) / 60))}:${two(Math.abs(offsetMinutes) % 60)}`;
    const cover = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: `${comparedAt} (${zone})` };
    const genuine = (await makeStaticRedline(await produceTrackedChanges(pair.original, pair.modified), pair.original, cover)).docx;
    const files = await unzip(genuine);
    brokenCase.damage(files);
    await tamper(page, 'static-made', 'staticRedline', await zip(files));
    await compare(page, pair.original, pair.modified, 'withheld');

    for (const check of CHECKS_FOR['static-redline']) {
      const shouldFail = expectedStaticFailures(brokenCase).includes(check);
      await expect(page.locator(`#report-static li[data-check="${check}"]`)).toHaveAttribute('data-passed', String(!shouldFail));
    }
    // Neither the static redline nor either PDF made from it is offered.
    for (const format of ['static', 'pdf', 'pdf-changed']) {
      await expect(page.locator(`#download-menu [data-format="${format}"]`)).toBeDisabled();
      await expect(page.locator(`#download-menu [data-format="${format}"]`)).toContainText('Not offered: a check failed');
    }
    // The viewer does not show a redline that failed, and no unverified counts are shown.
    await expect(page.locator('#viewer')).toBeHidden();
    expect(await shownNodes(page)).toBe(0);
    await expect(page.locator('#viewer-tools')).toBeHidden();
    await expect(page.getByRole('heading', { name: 'redline withheld' })).toBeVisible();
    await expect(page.locator('#viewer-message')).toContainText('did not pass its checks, so it is not shown');
    await expect(page.locator('#withheld-note')).toBeVisible();
    await expect(page.locator('#withheld-note')).toContainText('has been withheld');
    await expect(page.locator('#section-changes')).toBeHidden();
    // The tracked-changes file was fine and is still offered.
    await expect(page.locator('#download')).toHaveText('Download Word, tracked');
    expect((await download(page, 'tracked')).name).toBe('redline-tracked-changes.docx');
  });
}

test('a withheld output shows the first paragraph where it went wrong', async ({ page }) => {
  const brokenCase = BROKEN_CASES.find((c) => c.id === 'dropped-word')!;
  const pair = await buildPair(pairById(brokenCase.pairId));
  await initialize();
  await tamper(page, 'compared', 'trackedChanges', await breakOutput(await produceTrackedChanges(pair.original, pair.modified), brokenCase));
  await compare(page, pair.original, pair.modified, 'withheld');
  await openExport(page);
  await page.locator('#checks-toggle').click();
  const failure = page.locator('#report-tracked li[data-check="accept-all"] .failure');
  await expect(failure).toBeVisible();
  await expect(failure).toContainText('Where: main text, paragraph 2');
  await expect(failure).toContainText(/Expected: .*provide the Services with exceptional skill and care\./);
  await expect(failure).toContainText(/Found: .*provide the Services with exceptional and care\./);
});

test('the documents keep their own fonts, sizes, colours and spacing, in every view and whichever theme the site has', { tag: '@browser-only' }, async ({ page }) => {
  // The owner's rule: the design of the site stops at the edge of the page.
  const { AlignmentType, Document, Packer, Paragraph, TextRun } = await import('docx');
  const made = (days: string): Promise<Uint8Array> => Packer.toBuffer(new Document({ sections: [{ children: [
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 360 }, children: [new TextRun({ text: 'SUPPLY AGREEMENT', font: 'Georgia', size: 36, bold: true, color: '1F3864' })] }),
    new Paragraph({ alignment: AlignmentType.JUSTIFIED, indent: { left: 720 }, children: [new TextRun({ text: `The Customer pays within ${days} days.`, font: 'Courier New', size: 23, italics: true })] }),
  ] }] })).then((bytes) => new Uint8Array(bytes));
  await page.goto('/app');
  await chooseFiles(page, await made('30'), await made('45'));
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });

  const look = (view: string, words: string): Promise<string[]> => page.locator(view).evaluate((view, words) => {
    const hosts = [view, ...view.querySelectorAll('*')].flatMap((element) => element.shadowRoot ?? []);
    const part = hosts.flatMap((root) => Array.from(root.querySelectorAll<HTMLElement>('.page-box:not(.rl-cover) span'))).find((one) => one.textContent!.startsWith(words))!;
    const text = getComputedStyle(part);
    const block = getComputedStyle(part.closest('p')!);
    return [text.fontFamily.split(',')[0]!.replace(/"/g, ''), `${Math.round(parseFloat(text.fontSize) * 0.75 * 2) / 2}pt`, text.fontWeight, text.fontStyle, text.color, block.textAlign, `${Math.round(parseFloat(block.marginLeft) * 0.75)}pt`, `${Math.round(parseFloat(block.marginBottom) * 0.75)}pt`];
  }, words);
  const title = ['Georgia', '18pt', '700', 'normal', 'rgb(31, 56, 100)', 'center', '0pt', '18pt'];
  const clause = ['Courier New', '11.5pt', '400', 'italic', 'rgb(0, 0, 0)', 'justify', '36pt', '0pt'];
  for (const theme of ['dark', 'light']) {
    await page.evaluate((theme) => { document.documentElement.dataset.theme = theme; }, theme);
    await page.locator('#view-page').click();
    expect(await look('#doc', 'SUPPLY')).toEqual(title);
    expect(await look('#doc', 'The Customer')).toEqual(clause);
    await page.locator('#view-side').click();
    await expect.poll(() => look('#side-view', 'SUPPLY').catch(() => [])).toEqual(title);
    expect(await look('#side-view', 'The Customer')).toEqual(clause);
  }
  // The Word file that is downloaded names the same fonts.
  await openExport(page);
  await page.locator('#download-menu [data-format="static"]').click();
  const waiting = page.waitForEvent('download');
  await page.locator('#download').click();
  const xml = new TextDecoder().decode((await unzip(new Uint8Array(await readFile(await (await waiting).path())))).get('word/document.xml')!);
  expect(xml).toMatch(/w:ascii="Georgia"[\s\S]*SUPPLY AGREEMENT/);
  expect(xml).toMatch(/w:ascii="Courier New"[\s\S]*The Customer pays/);
});
