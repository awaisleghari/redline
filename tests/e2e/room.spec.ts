/**
 * Browser tests of the workspace around the redline: the room, the list of changes, the panel, side by side, and
 * reviewing. They are in the app, not in the outputs: nothing here is a check on a file (that is src/checker/).
 */
import { expect, test, type Page } from '@playwright/test';
import { Document, LevelFormat, Packer, Paragraph } from 'docx';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { initialize } from 'docxodus/core';
import { produceTrackedChanges } from '../../src/producer/produce';
import { asWord } from '../fixtures/insights';
import { buildPair, pairById } from '../fixtures/pairs';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
test.use({ storageState: { cookies: [], origins: [] } });

async function compare(page: Page, files?: { original: Uint8Array; modified: Uint8Array }, state = 'done'): Promise<string[]> {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('console', (message) => void (message.type() === 'error' && errors.push(message.text())));
  const pair = files ?? (await buildPair(pairById('several-changes')));
  await page.goto('/app');
  await page.locator('#original').setInputFiles({ name: 'Services Agreement v6.docx', mimeType: DOCX, buffer: Buffer.from(pair.original) });
  await page.locator('#modified').setInputFiles({ name: 'Services Agreement v7.docx', mimeType: DOCX, buffer: Buffer.from(pair.modified) });
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', state, { timeout: 60_000 });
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
  await expect(page.locator('.rl-change .rl-seen')).toHaveCount(total);
  await page.getByRole('button', { name: 'Review again' }).click();
  await expect(page.locator('.rl-change .rl-seen')).toHaveCount(0);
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

/** A contract of some pages in which only the second clause changes, so that most pages have no change on them. */
async function longPair(clauses = 120): Promise<{ original: Uint8Array; modified: Uint8Array }> {
  const contract = async (days: string): Promise<Uint8Array> => {
    const texts = Array.from({ length: clauses }, (_, i) => `${i + 1}. The Supplier shall deliver item ${i + 1} within ${i === 1 ? days : 'thirty'} days of the order, and shall keep a record of each delivery.`);
    return new Uint8Array(await Packer.toBuffer(new Document({ sections: [{ children: texts.map((text) => new Paragraph({ text })) }] })));
  };
  return { original: await contract('thirty'), modified: await contract('sixty') };
}

async function choosePdfs(page: Page): Promise<void> {
  for (const [role, days] of [['original', 'thirty'], ['modified', 'sixty']] as const) {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const sheet = doc.addPage([612, 792]);
    ['1. The Supplier shall deliver the Goods to the Customer.', `2. The Customer shall pay each invoice within ${days} days.`, '3. This Agreement is governed by the laws of England.'].forEach((text, i) => sheet.drawText(text, { x: 72, y: 700 - i * 42, size: 11, font }));
    await page.locator(`#${role}`).setInputFiles({ name: `${role}.pdf`, mimeType: 'application/pdf', buffer: Buffer.from(await doc.save()) });
  }
  await expect(page.locator('#create')).toBeEnabled();
}

/** Where a page of the room stands on the screen: its middle. */
const middleOf = (page: Page, n: number): Promise<{ x: number; y: number }> =>
  page.locator(`.room-page[data-page="${n}"]`).evaluate((sheet) => {
    const box = sheet.getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  });

test('every page on the wall opens when it is pressed, changed or not, bright enough to read; a double click does not close it', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, await longPair(320));
  const pages = await page.locator('.room-page').count();
  expect(pages).toBeGreaterThan(4);
  expect(await page.locator('.room-page.is-changed').count()).toBeLessThan(pages);
  const open = page.locator('.room-page.is-open');
  const settled = (): Promise<void> => page.locator('.room-page').first().evaluate(async (sheet) => {
    const place = (): string => { const box = sheet.getBoundingClientRect(); return `${box.x.toFixed(1)} ${box.y.toFixed(1)}`; };
    for (let was = '', same = 0; same < 8; ) { await new Promise(requestAnimationFrame); const now = place(); same = now === was ? same + 1 : 0; was = now; }
  });
  for (let n = 1; n <= pages; n++) {
    await settled();
    const at = await middleOf(page, n);
    await (n % 2 ? page.mouse.click(at.x, at.y) : page.mouse.dblclick(at.x, at.y));
    await expect(open).toHaveAttribute('data-page', String(n));
    await expect(open).toHaveCSS('opacity', '1');
    await expect(page.locator('#detail-where')).toHaveText(`Page ${n}`);
    await page.keyboard.press('Escape');
    await expect(open).toHaveCount(0);
  }
});

test('the panel lists the changes on the page in front: a small scroll leaves it as it is, and a press opens one or folds it away', { tag: '@browser-only' }, async ({ page }) => {
  const contract = async (term: string): Promise<Uint8Array> =>
    new Uint8Array(await Packer.toBuffer(new Document({ sections: [{ children: Array.from({ length: 100 }, (_, i) => new Paragraph({ text: `${i + 1}. The Supplier shall deliver item ${i + 1} within ${i % 3 ? 'thirty' : term} days of the order, and shall keep a record of each delivery.` })) }] })));
  await compare(page, { original: await contract('ten'), modified: await contract('sixty') });
  await page.locator('#view-page').click();
  const rows = page.locator('.rl-onpage');
  const pageOf = (n: number): Promise<number> => page.locator('#doc').evaluate((host, n) => new Set(Array.from(host.shadowRoot!.querySelectorAll<HTMLElement>(`.page-box[data-page="${n}"] [data-chg]`), (mark) => mark.dataset.chg)).size, n);
  await page.locator('.rl-change').nth(2).click();
  await expect(page.locator('#detail-where')).toHaveText('Page 2');
  await expect(rows).toHaveCount(await pageOf(2));
  expect(await rows.count()).toBeGreaterThan(5);
  await expect(page.locator('#detail-count')).toHaveText(`${await rows.count()} changes`);
  await expect(rows.nth(2)).toHaveAttribute('aria-expanded', 'true');

  // Scrolling within the page: nothing in the panel moves.
  const panel = (): Promise<string> => page.locator('#detail-page').evaluate((panel) => panel.innerHTML);
  const before = await panel();
  await page.locator('#viewer').hover();
  for (let i = 0; i < 6; i++) { await page.mouse.wheel(0, 20); await page.waitForTimeout(40); }
  expect(await panel()).toBe(before);

  // One at a time, and folded away again.
  await rows.nth(3).click();
  await expect(page.locator('.rl-onpage[aria-expanded="true"]')).toHaveCount(1);
  await expect(rows.nth(3)).toHaveAttribute('aria-expanded', 'true');
  await expect(page.locator('#detail-now')).toBeVisible();
  await rows.nth(3).click();
  await expect(page.locator('.rl-onpage[aria-expanded="true"]')).toHaveCount(0);
  await expect(page.locator('#detail-now')).toBeHidden();

  // Another page: its own list.
  await page.locator('#doc').evaluate((host) => host.shadowRoot!.querySelector('.page-box[data-page="3"]')!.scrollIntoView());
  await expect(page.locator('#detail-where')).toHaveText('Page 3');
  await expect(rows).toHaveCount(await pageOf(3));
});

/** Three clauses in each of which a figure changes, some pages apart, after a first page with no change. */
async function threeApart(): Promise<{ original: Uint8Array; modified: Uint8Array }> {
  const contract = async (days: string): Promise<Uint8Array> =>
    new Uint8Array(await Packer.toBuffer(new Document({ sections: [{ children: Array.from({ length: 260 }, (_, i) => new Paragraph({ text: `${i + 1}. The Supplier shall deliver item ${i + 1} within ${[2, 5, 90, 180].includes(i) ? days : 'thirty'} days of the order, and shall keep a record of each delivery.` })) }] })));
  return { original: await contract('thirty'), modified: await contract('sixty') };
}
const marksOf = (page: Page, n: number): ReturnType<Page['locator']> => page.locator(`#doc [data-chg="${n}"]`).first();

test('on the cover page the panel waits at the first change, and a small scroll there does not turn it', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, await threeApart());
  await page.locator('#view-page').click();
  await expect(page.locator('#detail-where')).toHaveText('Page 2');
  const before = await page.locator('#detail-page').innerHTML();
  await page.locator('#viewer').hover();
  for (let i = 0; i < 4; i++) { await page.mouse.wheel(0, 15); await page.waitForTimeout(40); }
  expect(await page.locator('#viewer').evaluate((viewer) => viewer.scrollTop)).toBeGreaterThan(30);
  expect(await page.locator('#detail-page').innerHTML()).toBe(before);
});

test('scrolling on and then changing the view shows the change the counter names, and the arrows go on from it', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, await threeApart());
  await page.locator('#view-page').click();
  await page.locator('.rl-change').nth(1).click();
  await page.waitForTimeout(200);
  const total = await page.locator('.rl-change').count();
  await marksOf(page, total - 1).evaluate((mark) => mark.scrollIntoView({ block: 'center' }));
  await expect(page.locator('#change-counter')).not.toHaveText(/^2 \//);
  const at = Number((await page.locator('#change-counter').textContent())!.split(' / ')[0]);
  await page.locator('#view-side').click();
  await expect(page.locator('#change-counter')).toHaveText(`${at} / ${total}`);
  await expect(page.locator('.rl-change[aria-current="true"]')).toHaveCount(1);
  await expect(page.locator('.rl-change').nth(at - 1)).toHaveAttribute('aria-current', 'true');
  await page.keyboard.press('k');
  await expect(page.locator('#change-counter')).toHaveText(`${at - 1} / ${total}`);
});

test('a folded row opens again in sight, and the keyboard keeps its place when the panel turns to another page', { tag: '@browser-only' }, async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 720 });
  const contract = async (term: string): Promise<Uint8Array> =>
    new Uint8Array(await Packer.toBuffer(new Document({ sections: [{ children: Array.from({ length: 100 }, (_, i) => new Paragraph({ text: `${i + 1}. The Supplier shall deliver item ${i + 1} within ${term} days of the order, and shall keep a record of each delivery.` })) }] })));
  await compare(page, { original: await contract('ten'), modified: await contract('sixty') });
  await page.locator('#view-page').click();
  const rows = page.locator('.rl-onpage');
  const last = (await rows.count()) - 1;
  await rows.nth(last).click();
  await rows.nth(last).click();
  await expect(page.locator('#detail-one')).toBeHidden();
  await page.locator('#page-changes').evaluate((list) => (list.scrollTop = 0));
  await rows.nth(last).evaluate((row) => row.scrollIntoView({ block: 'end' }));
  await rows.nth(last).click();
  await expect(page.locator('#detail-now')).toBeInViewport();
  // All of its words are in sight or, where they are taller than the list, the row is at the top with its words under it.
  const inside = await page.locator('#detail-one').evaluate((one) => {
    const list = document.getElementById('page-changes')!.getBoundingClientRect();
    return one.getBoundingClientRect().bottom <= list.bottom + 1 || Math.abs(one.parentElement!.getBoundingClientRect().top - list.top) <= 1;
  });
  expect(inside).toBe(true);

  await rows.nth(last).focus();
  await page.keyboard.press('j');
  await expect(page.locator('#detail-where')).toHaveText('Page 3');
  await expect(rows.first()).toBeFocused();
});

test('on a phone the change that is gone to is never behind the panel', { tag: '@browser-only' }, async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await compare(page);
  await page.locator('#view-page').click();
  const total = await page.locator('.rl-change').count();
  for (let n = 2; n <= total; n++) {
    await page.keyboard.press('j');
    await expect(page.locator('#change-counter')).toHaveText(`${n} / ${total}`);
    await expect.poll(() => marksOf(page, n).evaluate((mark) => {
      const box = mark.getClientRects()[0]!;
      return document.elementFromPoint(box.x + box.width / 2, box.y + box.height / 2)?.id;
    }), `change ${n}`).toBe('doc');
  }
});

test('side by side and the panel look like a redline: struck through and underlined, not shaded', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page);
  const look = (selector: string): Promise<{ line: string; background: string }[]> =>
    page.locator(selector).evaluateAll((marks) => marks.filter((mark) => mark.textContent!.trim() && mark.getClientRects().length).map((mark) => {
      const style = getComputedStyle(mark);
      return { line: style.textDecorationLine, background: style.backgroundColor };
    }));
  await page.locator('#view-side').click();
  for (const [kind, side, line] of [['deleted', 'was', 'line-through'], ['inserted', 'now', 'underline']] as const) {
    await page.locator(`.rl-change[data-kind="${kind}"]`).first().click();
    await expect(page.locator(`#side-${side} [data-here]`).first()).toBeVisible();
    for (const marks of [await look(`#side-${side} [data-here]`), await look(`#detail-${side} .rl-lit`)]) {
      expect(marks.length).toBeGreaterThan(0);
      for (const mark of marks) {
        expect(mark.line).toContain(line);
        expect(mark.background).toBe('rgba(0, 0, 0, 0)');
      }
    }
  }
});

/** The Checker finds a fault in one output, whatever the output is like. (Only what the page does then is tested here.) */
async function failCheck(page: Page, output: string): Promise<void> {
  await page.addInitScript((output) => {
    const RealWorker = window.Worker;
    window.Worker = class extends RealWorker {
      constructor(url: string | URL, options?: WorkerOptions) {
        super(url, options);
        if (options?.name !== 'redline-checker') return;
        this.addEventListener('message', ({ data }: MessageEvent) => {
          if (data?.report?.output !== output) return;
          data.report.passed = false;
          Object.assign(data.report.checks[0], { passed: false, failure: { message: 'Made to fail by a test.' } });
        });
      }
    };
  }, output);
}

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
  await compare(page, await longPair());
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

test('a page that could not be painted because the reader was already elsewhere is painted on the way back', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, await longPair());
  await page.locator('#view-page').click();
  await page.locator('#pages-changed').click();
  await expect(page.locator('#viewer-toast')).toContainText('changed pages');
  // In and out of the room, with the painting under way each time.
  await page.evaluate(async () => {
    const press = (id: string): void => document.getElementById(id)!.click();
    for (let i = 0; i < 3; i++) {
      press('view-everything');
      document.querySelector<HTMLElement>('[data-theme-toggle]')!.click();
      await new Promise(requestAnimationFrame);
      press('view-page');
      await new Promise((resolve) => setTimeout(resolve, 60));
    }
    press('view-everything');
  });
  const papers = (): Promise<number> => page.locator('.room-page').evaluateAll((sheets) => new Set(sheets.map((sheet) => (sheet as HTMLCanvasElement).getContext('2d')!.getImageData(1, 1, 1, 1).data.join())).size);
  await expect.poll(papers).toBe(1);
});

test('a comparison of PDFs that fails its checks says so in the middle, with its checks, and offers no views and no files', { tag: '@browser-only' }, async ({ page }) => {
  await failCheck(page, 'pdf-compare');
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/app');
  await choosePdfs(page);
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'withheld', { timeout: 60_000 });
  await expect(page.locator('#idle')).toBeHidden();
  await expect(page.getByRole('heading', { name: 'redline withheld' })).toBeInViewport();
  await expect(page.locator('#viewer-message')).toHaveText('Made to fail by a test.');
  await expect(page.locator('#view-everything')).toBeHidden();
  await page.locator('#withheld-checks').click();
  await expect(page.locator('#report-pdfcompare li[data-passed="false"]').first()).toBeVisible();
  await expect(page.locator('#download')).toBeDisabled();
  // The two drafts are still there, to compare again or to change.
  await page.locator('#export-close').click();
  await page.locator('#drawer-open').click();
  await expect(page.locator('#create-again')).toBeEnabled();
  await expect(page.locator('#withheld-note')).toBeVisible();
});

test('on a phone, where the panel stands behind a button, a withheld Word file is said over the document too', { tag: '@browser-only' }, async ({ page }) => {
  await failCheck(page, 'tracked-changes');
  await compare(page, undefined, 'withheld');
  const notice = page.locator('#withheld-notice');
  await expect(notice).toBeHidden();
  await page.setViewportSize({ width: 390, height: 844 });
  await expect(notice).toBeInViewport({ ratio: 1 });
  await expect(page.locator('#withheld-notice-text')).toHaveText('One of the two Word files did not pass its checks and has been withheld. See the checks.');
  await page.locator('#withheld-notice-open').click();
  await expect(page.locator('#report-tracked li[data-passed="false"]').first()).toBeVisible();
});

test('comparing again clears the comparison before it: no panel over Cancel, no drawer, no old list', { tag: '@browser-only' }, async ({ page }) => {
  // While `held` is a list, what the page asks of its workers waits in it.
  await page.addInitScript(() => {
    const RealWorker = window.Worker;
    window.Worker = class extends RealWorker {
      override postMessage(message: unknown, transfer?: unknown): void {
        const send = (): void => super.postMessage(message, transfer as Transferable[]);
        const { held } = window as unknown as { held?: (() => void)[] };
        if (held) held.push(send);
        else send();
      }
    };
  });
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto('/app');
  await choosePdfs(page);
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await page.locator('#view-page').click();
  await expect(page.locator('#detail')).toBeVisible();
  await page.locator('#drawer-open').click();
  // The work is held up, so that the comparison can be looked at while it runs, and cancelled.
  await page.evaluate(() => void ((window as unknown as { held?: (() => void)[] }).held = []));
  await page.locator('#create-again').click();
  await expect(page.locator('#loading')).toBeVisible();
  await expect(page.locator('body')).not.toHaveAttribute('data-drawer');
  await expect(page.locator('#detail')).toBeHidden();
  await expect(page.locator('.rl-change')).toHaveCount(0);
  await page.locator('#create-cancel').click({ timeout: 5000 });
  await page.evaluate(() => {
    const page = window as unknown as { held?: (() => void)[] };
    const waiting = page.held ?? [];
    delete page.held;
    for (const send of waiting) send();
  });
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'cancelled');
});

test('a redline that passed but cannot be drawn is not called a redline without changes', { tag: '@browser-only' }, async ({ page }) => {
  await page.route('**/pdf-flowing-view*.js', (route) => route.abort());
  await page.goto('/app');
  await choosePdfs(page);
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await expect(page.getByRole('heading', { name: 'redline not shown' })).toBeVisible();
  await expect(page.locator('#review-tally')).toHaveText('The changes cannot be listed without the redline.');
  expect(Number(await page.locator('#changes-total').textContent())).toBeGreaterThan(0);
  await expect(page.locator('#view-page')).toBeHidden();
});

test('with everything reviewed a change can still be read; two drafts that are the same stand side by side', { tag: '@browser-only' }, async ({ page }) => {
  const pair = await buildPair(pairById('one-word-change'));
  await compare(page, pair);
  const rows = page.locator('.rl-change');
  await rows.first().click();
  for (let i = await rows.count(); i > 0; i--) await page.locator('#mark-reviewed').click();
  await expect(page.locator('#detail-all')).toBeVisible();
  await rows.first().click();
  await expect(page.locator('#detail-one')).toBeVisible();
  await expect(page.locator('#detail-was')).not.toBeEmpty();
  await expect(page.locator('.rl-change .rl-seen')).toHaveCount(await rows.count());

  await compare(page, { original: pair.original, modified: pair.original });
  await expect(page.locator('#review-tally')).toHaveText('No changes to review');
  await page.locator('#view-side').click();
  for (const side of ['was', 'now']) await expect(page.locator(`#side-${side} .page-box`)).toContainText('Supplier');
});

test('the panels that wait outside the window can never push the workspace aside', { tag: '@browser-only' }, async ({ page }) => {
  for (const [width, height] of [[1440, 900], [390, 844]] as const) {
    await page.setViewportSize({ width, height });
    await page.goto('/app');
    // Whatever tries it: a browser bringing something into view, a search in the page, the keyboard.
    const moved = await page.evaluate(() => {
      const main = document.querySelector('.rl-main')!;
      main.scrollTo(400, 400);
      document.getElementById('detail')!.scrollIntoView({ block: 'end', inline: 'end' });
      return [main.scrollLeft, main.scrollTop, main.getBoundingClientRect().left - document.querySelector('.rl-main')!.parentElement!.getBoundingClientRect().left - (main as HTMLElement).offsetLeft, window.scrollX];
    });
    expect(moved).toEqual([0, 0, 0, 0]);
  }
});

test('the panel tells the words of the clause: not the redline\'s own notes, and a counted number apart from its words', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, { original: await asWord(['6. Indemnity', 'The Provider will indemnify the Client.']), modified: await asWord(['6. The Provider will indemnify the Client.']) });
  await page.locator('.rl-change', { hasText: 'Indemnity' }).first().click();
  await expect(page.locator('#detail-title')).toHaveText('6. Indemnity');
  await expect(page.locator('#detail-was')).toHaveText('6. Indemnity');
  await expect(page.locator('#detail-now')).toHaveText('6.');
  // The change that is the note says so once.
  await page.locator('.rl-change', { hasText: 'break removed' }).first().click();
  await expect(page.locator('#detail-was')).toHaveText('6. Indemnity');
  await expect(page.locator('#detail-now .rl-lit')).toHaveText('¶ break removed');

  const counted = async (days: number): Promise<Uint8Array> =>
    new Uint8Array(await Packer.toBuffer(new Document({
      numbering: { config: [{ reference: 'clauses', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.' }, { level: 1, format: LevelFormat.DECIMAL, text: '%1.%2' }] }] },
      sections: [{ children: [new Paragraph({ text: 'Payment', numbering: { reference: 'clauses', level: 0 } }), new Paragraph({ text: `The Customer pays within ${days} days.`, numbering: { reference: 'clauses', level: 1 } })] }],
    })));
  await compare(page, { original: await counted(30), modified: await counted(45) });
  await page.locator('.rl-change').first().click();
  await expect(page.locator('#detail-title')).toHaveText('1. Payment');
  await expect(page.locator('#detail-now')).toContainText('1.1 The Customer pays');
});
