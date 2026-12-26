/**
 * Stress test tooling: real contracts through the real page in a real browser. For each pair: add both files, create
 * the redline, look at what is shown, download the Word redline, the tracked-changes file, the PDF and the changed-pages
 * PDF, and check every downloaded file again outside the browser.
 *
 * Needs the built site and the converter:
 *   PDF_CONVERTER_URL=http://127.0.0.1:8099 npx vite preview --port 4180
 * Usage: npx tsx scripts/stress/browser.ts <ids.txt> <pair folder> <results.jsonl> <shard> <shards> [address]
 */
import { appendFileSync, existsSync, mkdirSync, readFileSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { chromium, type Page } from '@playwright/test';
import { checkChangedPages, checkPdfComplete, checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip } from '../../src/common/zip';

const [idsPath, folder, results, shard = '0', shards = '1', address = 'http://127.0.0.1:4180'] = process.argv.slice(2);
if (!idsPath || !folder || !results) throw new Error('usage: browser.ts <ids.txt> <folder> <results.jsonl> <shard> <shards> [address]');
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const done = new Set(existsSync(results) ? readFileSync(results, 'utf8').split('\n').filter(Boolean).map((l) => (JSON.parse(l) as { id: string }).id) : []);
const ids = readFileSync(idsPath, 'utf8').split('\n').filter(Boolean).filter((_, i) => i % Number(shards) === Number(shard));

const panel = async (page: Page, open: boolean): Promise<void> => {
  const shut = await page.locator('#export-sheet').evaluate((e: HTMLElement) => e.inert);
  if (shut === open) await page.locator(open ? '#export-open' : '#export-close').click();
};
async function download(page: Page, format: string): Promise<{ name: string; bytes: Uint8Array } | string> {
  await panel(page, true);
  const item = page.locator(`#download-menu [data-format="${format}"]`);
  if (await item.isDisabled()) return 'not offered';
  await item.click();
  const waiting = page.waitForEvent('download', { timeout: 200_000 }).then((f) => f, (e: Error) => String(e).slice(0, 100));
  await page.locator('#download').click();
  // (When no file will come, the page says so.)
  const refused = (async () => { for (;;) { await page.waitForTimeout(500); const s = page.locator('#pdf-status'); const state = await s.getAttribute('data-state').catch(() => ''); if (state === 'error' || state === 'note') { await page.waitForTimeout(1500); return `page says: ${((await s.textContent()) ?? '').slice(0, 200)}`; } } })().catch(() => 'closed');
  const file = await Promise.race([waiting, refused]);
  return typeof file === 'string' ? file : { name: file.suggestedFilename(), bytes: new Uint8Array(await readFile(await file.path())) };
}

const browser = await chromium.launch();
for (const id of ids) {
  if (done.has(id)) continue;
  const row: Record<string, unknown> = { id };
  const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, acceptDownloads: true, storageState: { cookies: [], origins: [{ origin: address, localStorage: [{ name: 'redline.view', value: 'page' }] }] } });
  const page = await context.newPage();
  const errors: string[] = [], outside: string[] = [];
  page.on('console', (m) => { if (m.type() === 'error') errors.push(m.text().slice(0, 200)); });
  page.on('pageerror', (e) => errors.push(e.message.slice(0, 200)));
  page.on('request', (r) => { const u = r.url(); if (!u.startsWith(address) && !/^(blob|data):/.test(u)) outside.push(u.slice(0, 100)); else if (r.method() !== 'GET') outside.push(`${r.method()} ${new URL(u).pathname}`); });
  try {
    const original = new Uint8Array(readFileSync(join(folder, id, 'original.docx'))), modified = new Uint8Array(readFileSync(join(folder, id, 'modified.docx')));
    await page.goto(`${address}/app`);
    await page.locator('#original').setInputFiles({ name: 'original.docx', mimeType: DOCX, buffer: Buffer.from(original) });
    await page.locator('#file-original').waitFor({ timeout: 60_000 });
    await page.locator('#modified').setInputFiles({ name: 'modified.docx', mimeType: DOCX, buffer: Buffer.from(modified) });
    await page.locator('#file-modified').waitFor({ timeout: 60_000 });
    await panel(page, false);
    const began = Date.now();
    await page.locator('#create').click();
    const status = page.locator('#status');
    await page.waitForFunction(() => /^(done|withheld|error)$/.test(document.querySelector<HTMLElement>('#status')?.dataset.state ?? ''), undefined, { timeout: 280_000 });
    Object.assign(row, { seconds: (Date.now() - began) / 1000, state: await status.getAttribute('data-state'), said: (await status.textContent())?.trim(), fallback: await status.getAttribute('data-used-fallback'), engineMs: Number(await status.getAttribute('data-engine-ms')) });
    row.sheets = await page.locator('#doc .page-box').count();
    if (row.state !== 'error') {
      await page.waitForTimeout(700);
      mkdirSync(join(folder, id, 'page'), { recursive: true });
      await page.screenshot({ path: join(folder, id, 'page', 'view.png') });
      const tracked = await download(page, 'tracked');
      if (typeof tracked === 'string') row.tracked = tracked;
      else { const r = await checkTrackedChanges({ original, modified, output: tracked.bytes }); row.tracked = r.passed ? 'downloaded and passed again' : `downloaded, FAILED: ${r.checks.filter((c) => !c.passed).map((c) => c.id).join(', ')}`; }
      const redline = await download(page, 'static');
      if (typeof redline === 'string') row.static = redline;
      else {
        // (The time of the comparison is known to the page alone: it is read from the cover page and must be one of these minutes.)
        const cover = new TextDecoder().decode((await unzip(redline.bytes)).get('word/document.xml')).slice(0, 60_000).replace(/<[^>]+>/g, '');
        const comparedAt = /\d{1,2} [A-Z][a-z]+ \d{4} at \d{2}:\d{2} \(UTC[^)]*\)/.exec(cover)?.[0] ?? 'no time on the cover page';
        const s = await checkStaticRedline({ original, modified, output: redline.bytes, originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt });
        row.comparedAt = comparedAt;
        row.static = s.passed ? 'downloaded and passed again' : `downloaded, FAILED: ${s.checks.filter((c) => !c.passed).map((c) => c.id).join(', ')}`;
        const at = Date.now();
        const pdf = await download(page, 'pdf');
        row.pdfSeconds = (Date.now() - at) / 1000;
        row.pdfSaid = (await page.locator('#pdf-status').textContent())?.trim().slice(0, 200);
        if (typeof pdf === 'string') row.pdf = pdf;
        else {
          const r = await checkPdfComplete({ staticRedline: redline.bytes, pdf: pdf.bytes });
          row.pdf = r.passed ? 'downloaded and passed again' : `downloaded, check says: ${r.checks[0]?.failure?.found ?? r.checks[0]?.failure?.message}`;
          const changed = await download(page, 'pdf-changed');
          if (typeof changed === 'string') row.changed = changed;
          else { const c = await checkChangedPages({ staticRedline: redline.bytes, pdf: pdf.bytes, changedPages: changed.bytes }); row.changed = c.passed ? 'downloaded and passed again' : `downloaded, FAILED: ${c.checks.filter((x) => !x.passed).map((x) => x.id).join(', ')}`; }
        }
        await page.screenshot({ path: join(folder, id, 'page', 'export.png') });
      }
    }
  } catch (error) { row.error = String(error).slice(0, 300); }
  Object.assign(row, { errors, outside: [...new Set(outside)] });
  await context.close();
  appendFileSync(results, JSON.stringify(row) + '\n');
}
await browser.close();
