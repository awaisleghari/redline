/**
 * Browser tests of the workspace around the redline: the room, the list of changes, the panel, side by side, and
 * reviewing. They are in the app, not in the outputs: nothing here is a check on a file (that is src/checker/).
 */
import { expect, test, type Page } from '@playwright/test';
import { Document, Packer, Paragraph } from 'docx';
import { initialize } from 'docxodus/core';
import { produceTrackedChanges } from '../../src/producer/produce';
import { buildPair, pairById } from '../fixtures/pairs';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
test.use({ storageState: { cookies: [], origins: [] } });

async function compare(page: Page, files?: { original: Uint8Array; modified: Uint8Array }): Promise<string[]> {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('console', (message) => void (message.type() === 'error' && errors.push(message.text())));
  const pair = files ?? (await buildPair(pairById('several-changes')));
  await page.goto('/app');
  await page.locator('#original').setInputFiles({ name: 'Services Agreement v6.docx', mimeType: DOCX, buffer: Buffer.from(pair.original) });
  await page.locator('#modified').setInputFiles({ name: 'Services Agreement v7.docx', mimeType: DOCX, buffer: Buffer.from(pair.modified) });
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  return errors;
}

test('a comparison opens on everything: one page on the wall for each page of the redline, one row for each change', { tag: '@browser-only' }, async ({ page }) => {
  const errors = await compare(page);
  await expect(page.locator('.rl-main')).toHaveAttribute('data-view', 'everything');
  const pages = await page.locator('#doc').evaluate((host) => host.shadowRoot!.querySelectorAll('.page-box').length);
  await expect(page.locator('.room-page')).toHaveCount(pages);
  const total = Number((await page.locator('#change-counter').textContent())!.split('/')[1]);
  expect(total).toBeGreaterThan(1);
  await expect(page.locator('.rl-change')).toHaveCount(total);
  await expect(page.locator('#room-where')).toHaveText(new RegExp(`^${pages} pages?, ${total} changes$`));
  await expect(page.locator('#room')).toHaveAttribute('data-lit', '');
  // The pages the room is painted from are laid out, but not on view.
  await expect(page.locator('#doc .page-box').first()).toBeHidden();
  expect(errors).toEqual([]);
});

test('each row says the words that changed, exactly as they stand in the redline, and its page', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page);
  const inDocument = await page.locator('#doc').evaluate((host) => (host.shadowRoot!.textContent ?? '').replace(/\s+/g, ' '));
  for (const row of await page.locator('.rl-change').all()) {
    const words = (await row.locator('.rl-changewords').textContent())!;
    expect(inDocument).toContain(words);
    const n = await row.evaluate((element) => Array.from(document.querySelectorAll('.rl-change')).indexOf(element) + 1);
    const at = await page.locator('#doc').evaluate((host, change) => (host.shadowRoot!.querySelector(`[data-chg="${change}"]`)!.closest('.page-box') as HTMLElement).dataset.page, n);
    await expect(row.locator('.rl-changepage')).toHaveText(at!);
  }
});

test('pressing a change opens its page and tells it: was, now; reviewing ticks it and goes to the next, to the end', { tag: '@browser-only' }, async ({ page }) => {
  const errors = await compare(page);
  const rows = page.locator('.rl-change');
  const total = await rows.count();
  await rows.first().click();
  await expect(page.locator('#detail')).toBeVisible();
  await expect(rows.first()).toHaveAttribute('aria-current', 'true');
  await expect(page.locator('.room-page.is-open')).toHaveAttribute('data-page', (await rows.first().locator('.rl-changepage').textContent())!);
  await expect(page.locator('#change-counter')).toHaveText(`1 / ${total}`);
  for (let i = 0; i < total; i++) await page.locator('#mark-reviewed').click();
  await expect(page.locator('#review-tally')).toHaveText(`All ${total} reviewed`);
  await expect(page.getByRole('heading', { name: 'You have seen everything.' })).toBeVisible();
  await expect(page.locator('.rl-seen')).toHaveCount(total);
  await page.getByRole('button', { name: 'Review again' }).click();
  await expect(page.locator('.rl-seen')).toHaveCount(0);
  expect(errors).toEqual([]);
});

test('from the keyboard: J and K step through the changes, R reviews, Escape closes the page', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page);
  await page.keyboard.press('j');
  await expect(page.locator('#change-counter')).toHaveText(/^1 \//);
  await expect(page.locator('#room')).toHaveAttribute('data-open', '');
  await page.keyboard.press('j');
  await expect(page.locator('#change-counter')).toHaveText(/^2 \//);
  await page.keyboard.press('k');
  await expect(page.locator('#change-counter')).toHaveText(/^1 \//);
  await page.keyboard.press('r');
  await expect(page.locator('#review-tally')).toHaveText(/^1 of/);
  await page.keyboard.press('Escape');
  await expect(page.locator('#room')).not.toHaveAttribute('data-open', '');
  await expect(page.locator('#detail')).toBeHidden();
});

test('the three views show the same change; the view is remembered; side by side leaves out the other side\'s words', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page);
  const deleted = page.locator('.rl-change[data-kind="deleted"]').first();
  const words = (await deleted.locator('.rl-changewords').textContent())!;
  await deleted.click();
  await page.locator('#view-side').click();
  await expect(page.locator('#side-was [data-here]').first()).toBeVisible();
  await expect(page.locator('#side-was')).toContainText(words);
  await expect(page.locator('#side-now [data-here]').first()).toBeHidden();
  await page.locator('#view-page').click();
  await expect(page.locator('#doc .rl-cur').first()).toBeInViewport();
  expect(await page.evaluate(() => localStorage.getItem('redline.view'))).toBe('page');
});

test('one kind of change can be listed on its own, and a second press lists all of them again', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page);
  const total = await page.locator('.rl-change:visible').count();
  const button = page.locator('#summary [data-kind="inserted"]');
  await button.click();
  await expect(page.locator('.rl-change:visible')).toHaveCount(await page.locator('.rl-change[data-kind="inserted"]').count());
  await button.click();
  await expect(page.locator('.rl-change:visible')).toHaveCount(total);
});

test('on a phone the list is a drawer, one change is a panel at the foot, and nothing scrolls sideways', { tag: '@browser-only' }, async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await compare(page);
  await expect(page.locator('#side')).toBeHidden();
  await page.locator('#drawer-open').click();
  await expect(page.locator('#side')).toBeVisible();
  await page.locator('.rl-change').nth(1).click();
  await expect(page.locator('#side')).toBeHidden();
  await expect(page.locator('#detail')).toBeVisible();
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
});

/** The colour of the paper of a page on the wall: it differs between the dark and the light room. */
const paperOf = (page: Page, n: number): Promise<number[]> =>
  page.locator(`.room-page[data-page="${n}"]`).evaluate((sheet: HTMLCanvasElement) => Array.from(sheet.getContext('2d')!.getImageData(1, 1, 1, 1).data));

test('what the reader must know about the documents is said in every view, and gives way while a page is open', { tag: '@browser-only' }, async ({ page }) => {
  const pair = await buildPair(pairById('several-changes'));
  await initialize();
  await compare(page, { original: await produceTrackedChanges(pair.original, pair.modified), modified: pair.original });
  const notice = page.locator('#tracked-notice');
  for (const view of ['everything', 'page', 'side']) {
    await page.locator(`#view-${view}`).click();
    await expect(notice).toBeVisible();
    await expect(notice).toBeInViewport({ ratio: 1 });
  }
  await page.locator('#view-everything').click();
  await page.locator('.rl-change').first().click();
  await expect(notice).toBeHidden();
  await page.keyboard.press('Escape');
  await expect(notice).toBeVisible();
});

test('the room holds every page, also after the Page view was set to the changed pages only', { tag: '@browser-only' }, async ({ page }) => {
  // Long enough for pages with no change on them; only the second clause changes.
  const contract = async (days: string): Promise<Uint8Array> => {
    const clauses = Array.from({ length: 120 }, (_, i) => `${i + 1}. The Supplier shall deliver item ${i + 1} within ${i === 1 ? days : 'thirty'} days of the order, and shall keep a record of each delivery.`);
    return new Uint8Array(await Packer.toBuffer(new Document({ sections: [{ children: clauses.map((text) => new Paragraph({ text })) }] })));
  };
  await compare(page, { original: await contract('thirty'), modified: await contract('sixty') });
  const plain = await page.locator('.room-page:not(.is-changed)').last().getAttribute('data-page');
  await page.locator('#view-page').click();
  await page.locator('#pages-changed').click();
  await expect(page.locator('#viewer-toast')).toContainText('changed pages');
  await page.locator('#view-everything').click();
  // A page that is left out cannot be painted again, and would keep the paper of the dark room.
  const before = await paperOf(page, Number(plain));
  await page.locator('[data-theme-toggle]').click();
  await expect.poll(() => paperOf(page, 1)).not.toEqual(before);
  await expect.poll(async () => (await paperOf(page, Number(plain))).join() === (await paperOf(page, 1)).join()).toBe(true);
  // The choice itself is kept.
  await page.locator('#view-page').click();
  await expect(page.locator('#pages-changed')).toHaveAttribute('aria-pressed', 'true');
  await expect(page.locator('#doc .rl-gap').first()).toBeVisible();
});

test('a download that fails after the Export panel was closed says so where the reader is', { tag: '@browser-only' }, async ({ page }) => {
  let answer: () => void = () => undefined;
  await page.route('**/api/pdf', async (route) => {
    await new Promise<void>((resolve) => (answer = resolve));
    await route.fulfill({ status: 422, contentType: 'text/plain', body: 'The document could not be converted to PDF.' });
  });
  await compare(page);
  await page.locator('#export-open').click();
  await page.locator('#download').click();
  await page.locator('#export-close').click();
  await expect(page.locator('#export-open')).toHaveText(/^Preparing PDF/);
  await page.locator('.rl-change').first().click();
  answer();
  await expect(page.locator('#export-notice')).toBeVisible();
  await expect(page.locator('#export-notice')).toContainText((await page.locator('#pdf-status').textContent())!);
  await expect(page.locator('#export-open')).toHaveText('Export');
  await page.locator('#export-notice-open').click();
  await expect(page.locator('#pdf-status')).toBeInViewport();
  await page.locator('#export-close').click();
  await expect(page.locator('#export-notice')).toBeHidden();
});

test('the browser keeps its own zoom keys where there is no page to zoom', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page);
  const taken = (): Promise<boolean> => page.evaluate(() => !document.body.dispatchEvent(new KeyboardEvent('keydown', { key: '+', ctrlKey: true, bubbles: true, cancelable: true })));
  expect(await taken()).toBe(false);
  await page.locator('#view-page').click();
  await expect(page.locator('#zoom-reset')).toHaveText('100%');
  expect(await taken()).toBe(true);
  await expect(page.locator('#zoom-reset')).toHaveText('115%');
});

test('on a phone everything the list holds can be reached before a comparison, and the page can be zoomed', { tag: '@browser-only' }, async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/app');
  await page.locator('#drawer-open').click();
  for (const name of ['Source code', 'Documentation']) await expect(page.getByRole('link', { name })).toBeInViewport();
  await expect(page.locator('#side [data-theme-toggle]')).toBeInViewport();
  await page.keyboard.press('Escape');
  await compare(page);
  await page.locator('#view-page').click();
  await page.locator('#zoom-in').click();
  await expect(page.locator('#zoom-reset')).toHaveText('115%');
  // The page starts below the tools, however many rows they need.
  const [tools, viewer] = [await page.locator('#viewer-tools').boundingBox(), await page.locator('#viewer').boundingBox()];
  expect(viewer!.y).toBeGreaterThanOrEqual(tools!.y + tools!.height);
});
