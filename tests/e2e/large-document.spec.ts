/**
 * A 100-page contract must compare in the browser, in the Web Worker, in a
 * reasonable time, and the page must stay responsive while it does.
 */
import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { unzip } from '../../src/common/zip';
import { buildLargeContract } from '../fixtures/large';
import { readTrackedChanges } from '../helpers/tracked-changes';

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

test('a 100-page contract compares in the browser', async ({ page }) => {
  const contract = await buildLargeContract();
  expect(contract.words).toBeGreaterThan(45_000); // about 100 pages at 450 words a page

  await page.goto('/app');
  await page.locator('#original').setInputFiles({ name: 'original.docx', mimeType: DOCX_MIME, buffer: Buffer.from(contract.original) });
  await page.locator('#modified').setInputFiles({ name: 'modified.docx', mimeType: DOCX_MIME, buffer: Buffer.from(contract.modified) });

  // While the workers are busy, the page's own thread keeps ticking: count 50 ms timer ticks. The longest pause is noted
  // twice: up to the moment the engine's work is handed back, and over the whole run (which ends with the page laying the
  // redline out as pages, work only the page itself can do).
  await page.evaluate(() => {
    const w = window as unknown as { longestGapMs: number; longestGapWhileComparingMs?: number };
    w.longestGapMs = 0;
    let last = performance.now();
    setInterval(() => {
      const now = performance.now();
      w.longestGapMs = Math.max(w.longestGapMs, now - last);
      last = now;
    }, 50);
    const status = document.getElementById('status')!;
    new MutationObserver(() => {
      if (status.dataset.engineMs && w.longestGapWhileComparingMs === undefined) w.longestGapWhileComparingMs = Math.max(w.longestGapMs, performance.now() - last);
    }).observe(status, { attributes: true });
  });

  const started = Date.now();
  await closeExport(page);
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  // 'done' means the independent Checker also read all 100 pages and passed the output.
  await expect(page.locator('#report-tracked li[data-passed="true"]')).toHaveCount(6);
  await expect(page.locator('#report-static li[data-passed="true"]')).toHaveCount(9);
  await expect(page.locator('#doc').getByText('Comparison of documents')).toBeVisible({ timeout: 30_000 });
  const wallMs = Date.now() - started;
  const engineMs = Number(await page.locator('#status').getAttribute('data-engine-ms'));
  const gaps = await page.evaluate(() => {
    const w = window as unknown as { longestGapMs: number; longestGapWhileComparingMs: number };
    return { whole: w.longestGapMs, comparing: w.longestGapWhileComparingMs };
  });
  const pages = page.locator('#doc .page-box');
  const count = await pages.count();
  console.log(`100-page contract: engine ${engineMs} ms, click-to-done (both Word files made, checked and laid out as ${count} pages) ${wallMs} ms, longest main-thread pause ${Math.round(gaps.comparing)} ms while comparing and checking, ${Math.round(gaps.whole)} ms in all`);

  // Generous ceilings: this guards against a collapse in speed, not small drifts.
  expect(engineMs).toBeLessThan(30_000);
  // The page itself never froze for long while the engine and the Checker worked,
  expect(gaps.comparing).toBeLessThan(1_000);
  // and laying a hundred pages out, which the page must do itself, holds it for a few seconds at the very most.
  expect(gaps.whole).toBeLessThan(4_000);

  // The redline is on the screen as pages: about a hundred of them, each with words on it, and no word lost or repeated.
  expect(count).toBeGreaterThan(60);
  const sheets = await page.locator('#doc').evaluate((host) =>
    Array.from(host.shadowRoot!.querySelectorAll('.page-box')).map((box) => {
      const copy = box.querySelector(':scope > .page-content')!.cloneNode(true) as HTMLElement;
      for (const marker of Array.from(copy.querySelectorAll('[data-list-marker], .footnote-ref'))) marker.remove();
      return copy.textContent!.replace(/\s+/g, '');
    }),
  );
  expect(sheets.filter((words) => words.length < 200).length).toBeLessThanOrEqual(2);

  // The PDF of the whole contract: converted by the server, read back and checked page by page in the browser.
  const pdfStarted = Date.now();
  const pdfDownload = page.waitForEvent('download', { timeout: 180_000 });
  await openExport(page);
  await page.locator('#download').click();
  expect((await pdfDownload).suggestedFilename()).toBe('redline.pdf');
  await expect(page.locator('#pdf-status')).toHaveText('The PDF is ready.');
  await expect(page.locator('#report-pdf li[data-passed="true"]')).toHaveCount(1);
  console.log(`100-page contract: PDF made, checked and downloaded in ${Date.now() - pdfStarted} ms`);
  // The words on the pages are the words of the static redline, read here from the Word file itself.
  await openExport(page);
  await page.locator('#download-menu [data-format="static"]').click();
  const staticPromise = page.waitForEvent('download');
  await openExport(page);
  await page.locator('#download').click();
  const staticXml = new TextDecoder().decode((await unzip(new Uint8Array(await readFile(await (await staticPromise).path())))).get('word/document.xml')!);
  const unescape = (text: string): string => text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  expect(sheets.join('')).toBe(Array.from(staticXml.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g), (match) => unescape(match[1]!)).join('').replace(/\s+/g, ''));

  await openExport(page);
  await page.locator('#download-menu [data-format="tracked"]').click();
  const downloadPromise = page.waitForEvent('download');
  await openExport(page);
  await page.locator('#download').click();
  const redline = new Uint8Array(await readFile(await (await downloadPromise).path()));
  const found = await readTrackedChanges(redline);
  // Every edit made to the modified version shows up as some tracked change.
  expect(found.parts.body.insertions.length).toBeGreaterThanOrEqual(contract.edits.wordChanges);
  expect(found.parts.body.deletions.length).toBeGreaterThanOrEqual(contract.edits.wordChanges);
  expect(found.parts.body.movedFrom.length).toBeGreaterThanOrEqual(contract.edits.movedParagraphs);
  expect(found.parts.body.movedTo.length).toBe(found.parts.body.movedFrom.length);
  // The generated edits include a block of consecutive paragraphs moved together.
  expect(found.parts.body.movedFrom.length).toBeGreaterThan(contract.edits.movedParagraphs);
});
