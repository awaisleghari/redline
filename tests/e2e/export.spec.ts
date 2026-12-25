/** Browser tests of what Export offers beside the redline: the issues list, the summary after a PDF, and the clean copy. */
import { readFile } from 'node:fs/promises';
import { expect, test, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { ORIGINAL, MODIFIED, asPdf, asWord } from '../fixtures/insights';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
test.use({ storageState: { cookies: [], origins: [] } });

async function compare(page: Page, original: Uint8Array, modified: Uint8Array, as: 'word' | 'pdf' = 'word'): Promise<string[]> {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  await page.goto('/app');
  for (const [role, bytes] of [['original', original], ['modified', modified]] as const) {
    await page.locator(`#${role}`).setInputFiles({ name: `${role}.${as === 'word' ? 'docx' : 'pdf'}`, mimeType: as === 'word' ? DOCX : 'application/pdf', buffer: Buffer.from(bytes) });
  }
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await page.locator('#export-open').click();
  return errors;
}
const pick = (page: Page, format: string) => page.locator(`.rl-item[data-format="${format}"]`).click();
async function take(page: Page): Promise<{ name: string; bytes: Buffer }> {
  const [file] = await Promise.all([page.waitForEvent('download'), page.locator('#download').click()]);
  return { name: file.suggestedFilename(), bytes: await readFile(await file.path()) };
}
const xmlOf = async (docx: Buffer, part = 'word/document.xml'): Promise<string> => (await (await JSZip.loadAsync(docx)).file(part)?.async('string')) ?? '';

test('the issues list, as a Word table and as a spreadsheet, whole or with only what is material', { tag: '@browser-only' }, async ({ page }) => {
  // One clause differs in its punctuation alone.
  const minor = 'Notices must be sent by email, and by post.';
  const last = ['8. Notices', minor];
  const modZip = await JSZip.loadAsync(await asWord([...MODIFIED, ...last.map((line) => line.replace('email,', 'email;'))]));
  modZip.file('word/document.xml', (await modZip.file('word/document.xml')!.async('string')).replace(/<w:r>(<w:t[^>]*>The Provider will keep)/, '<w:r><w:rPr><w:b/></w:rPr>$1'));
  const errors = await compare(page, await asWord([...ORIGINAL, ...last]), await modZip.generateAsync({ type: 'uint8array' }));
  await expect(page.locator('#option-issues')).toBeHidden();
  await pick(page, 'issues-docx');
  await expect(page.locator('#issues-all')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#issues-note')).toHaveText(/^\d+ rows, one for each clause whose words changed\. Changes of formatting are not in it\.$/);
  const word = await take(page);
  expect(word.name).toBe('issues-list.docx');
  const xml = await xmlOf(word.bytes);
  for (const words of ['$50,000', '$75,000', 'w:orient="landscape"']) expect(xml).toContain(words);
  await expect(page.locator('#group-issues li[data-passed="true"]')).toHaveCount(2);

  await pick(page, 'issues-csv');
  const all = (await take(page)).bytes.toString('utf8');
  expect(all).toContain('by email; and by post');
  await page.locator('#issues-material').click();
  await expect(page.locator('#issues-note')).toHaveText(/^\d+ of \d+ rows\. 1 left out, taken by fixed rules for punctuation/);
  const material = await take(page);
  expect(material.name).toBe('issues-list.csv');
  expect(material.bytes.toString('utf8')).not.toContain('by email; and by post');
  expect(material.bytes.toString('utf8')).toContain('$75,000');
  // Its two checks are counted once, however often it is made.
  await expect(page.locator('#group-issues li')).toHaveCount(2);
  await expect(page.locator('#checks-summary')).toHaveText(`${await page.locator('.rl-report li').count()} of ${await page.locator('.rl-report li').count()} checks passed`);
  expect(errors).toEqual([]);
});

test('the clean copy: what it took out is said, hidden text is kept unless asked for, and nothing is chosen for the next comparison', { tag: '@browser-only' }, async ({ page }) => {
  const zip = await JSZip.loadAsync(await asWord(MODIFIED));
  const run = (words: string, look = ''): string => `<w:r><w:rPr>${look}</w:rPr><w:t xml:space="preserve">${words}</w:t></w:r>`;
  zip.file('word/document.xml', (await zip.file('word/document.xml')!.async('string')).replace(/<w:sectPr/, `<w:p>${run('Our walk-away price is lower.', '<w:vanish/>')}${run('Costs are shared')}<w:ins w:id="900" w:author="Secret Lawyer" w:date="2026-12-01T10:00:00Z">${run(' equally')}</w:ins>${run('.')}</w:p><w:sectPr`));
  zip.file('docProps/core.xml', (await zip.file('docProps/core.xml')!.async('string')).replace(/<\/cp:coreProperties>/, '<cp:category>Secret Lawyer</cp:category></cp:coreProperties>'));
  const dirty = await zip.generateAsync({ type: 'uint8array' });
  const errors = await compare(page, await asWord(ORIGINAL), dirty);
  await pick(page, 'clean');
  const box = page.locator('#remove-hidden');
  await expect(box).not.toBeChecked();
  const kept = await take(page);
  expect(kept.name).toBe('clean-copy.docx');
  await expect(page.locator('#pdf-status')).toBeVisible();
  await expect(page.locator('#pdf-status')).toContainText('accepted 1 tracked change');
  await expect(page.locator('#pdf-status')).toContainText('1 piece of hidden text is still in it');
  expect(await xmlOf(kept.bytes, 'docProps/core.xml')).not.toContain('Secret Lawyer');
  expect(await xmlOf(kept.bytes)).not.toMatch(/<w:(ins|del|commentReference)\b/);
  // From the keyboard, as any checkbox.
  await box.focus();
  await page.keyboard.press('Space');
  await expect(box).toBeChecked();
  await expect(page.locator('#pdf-status')).toHaveText('');
  expect(await xmlOf((await take(page)).bytes)).not.toContain('walk-away');
  await expect(page.locator('#pdf-status')).not.toContainText('still in it');
  await expect(page.locator('#group-clean li[data-passed="true"]')).toHaveCount(3);

  // A new comparison starts with the redline again, and with nothing ticked.
  await page.locator('#export-close').click();
  await page.locator('#create-again').click();
  await expect(page.locator('#download')).toHaveAttribute('data-format', 'pdf', { timeout: 60_000 });
  await expect(box).not.toBeChecked();
  expect(errors).toEqual([]);
});

test('two PDFs: the summary follows the last page only when asked for; there is no clean copy of a PDF', { tag: '@browser-only' }, async ({ page }) => {
  const errors = await compare(page, await asPdf(ORIGINAL), await asPdf(MODIFIED), 'pdf');
  await expect(page.locator('.rl-item[data-format="clean"]')).toBeHidden();
  await expect(page.locator('#add-summary')).not.toBeChecked();
  const plain = await take(page);
  expect(plain.name).toBe('redline-flowing.pdf');
  await page.locator('#option-summary').click();
  const longer = await take(page);
  expect(longer.name).toBe('redline-flowing-internal.pdf');
  const pagesOf = async (pdf: Buffer): Promise<number> => (await PDFDocument.load(pdf)).getPageCount();
  expect(await pagesOf(longer.bytes)).toBeGreaterThan(await pagesOf(plain.bytes));
  await page.locator('#option-summary').click();
  expect((await take(page)).bytes.equals(plain.bytes)).toBe(true);
  await pick(page, 'issues-docx');
  expect((await take(page)).name).toBe('issues-list.docx');
  expect(errors).toEqual([]);
});

for (const [format, message, group, said] of [
  ['clean', 'docx-scrubbed', 'clean', 'The clean copy was withheld'],
] as const) {
  test(`${format}: a file that fails its checks is withheld, and the checks say why`, { tag: '@browser-only' }, async ({ page }) => {
    // The engine's answer is replaced by another document on its way to the page.
    const other = Array.from(await asWord(['Another agreement altogether.']));
    await page.addInitScript(({ message, other }) => {
      const Real = window.Worker;
      window.Worker = class extends Real {
        constructor(url: string | URL, options?: WorkerOptions) {
          super(url, options);
          this.addEventListener('message', (event) => {
            if (event.data?.type === message) event.data.docx = new Uint8Array(other).buffer;
          });
        }
      };
    }, { message, other });
    await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
    await pick(page, format);
    let given = false;
    page.on('download', () => { given = true; });
    await page.locator('#download').click();
    await expect(page.locator('#pdf-status')).toContainText(said);
    await expect(page.locator('#pdf-status')).toHaveAttribute('data-state', 'error');
    await expect(page.locator(`#report-${group} li[data-passed="false"]`).first()).toBeVisible();
    expect(given).toBe(false);
  });
}

test('on a phone every choice can be reached and nothing is wider than the screen', { tag: '@browser-only' }, async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 720 });
  await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
  for (const format of ['issues-csv', 'clean']) {
    await pick(page, format);
    await page.locator('#download').scrollIntoViewIfNeeded();
    await expect(page.locator('#download')).toBeInViewport({ ratio: 1 });
    expect(await page.locator('#export-sheet').evaluate((sheet) => sheet.scrollWidth <= sheet.clientWidth)).toBe(true);
    if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/phone-${format}.png` });
  }
});

test('only formatting changed: no issues list is offered, and the panel says why', { tag: '@browser-only' }, async ({ page }) => {
  const plain = await asWord(ORIGINAL);
  const zip = await JSZip.loadAsync(plain);
  zip.file('word/document.xml', (await zip.file('word/document.xml')!.async('string')).replace(/<w:r>(<w:t[^>]*>The Provider will keep)/, '<w:r><w:rPr><w:b/></w:rPr>$1'));
  await compare(page, plain, await zip.generateAsync({ type: 'uint8array' }));
  await expect(page.locator('#card-formatting .rl-count')).toHaveText('1');
  await expect(page.locator('.rl-item[data-format="issues-docx"]')).toBeDisabled();
  await expect(page.locator('.rl-item[data-format="issues-docx"] .rl-itemsub')).toHaveText('Not offered: only formatting changed');
});

test('a clean copy asked for before Export was closed: that hidden text is still in it is said over the document', { tag: '@browser-only' }, async ({ page }) => {
  const zip = await JSZip.loadAsync(await asWord(MODIFIED));
  zip.file('word/document.xml', (await zip.file('word/document.xml')!.async('string')).replace(/<w:sectPr/, '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Our walk-away price is lower.</w:t></w:r></w:p><w:sectPr'));
  await compare(page, await asWord(ORIGINAL), await zip.generateAsync({ type: 'uint8array' }));
  await pick(page, 'clean');
  await Promise.all([page.waitForEvent('download'), page.evaluate(() => { document.getElementById('download')!.click(); document.getElementById('export-close')!.click(); })]);
  await expect(page.locator('#export-notice-text')).toContainText('1 piece of hidden text is still in it');
});
