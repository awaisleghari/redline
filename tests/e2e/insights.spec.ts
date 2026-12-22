/** Browser tests of the Insights view: what it lists, going from a finding to its place in the redline, and copying. */
import { expect, test, type Locator, type Page } from '@playwright/test';
import { Document, Footer, HeadingLevel, LevelFormat, Packer, PageNumber, Paragraph, TextRun } from 'docx';
import { ORIGINAL, MODIFIED, asPdf, asWord } from '../fixtures/insights';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
test.use({ storageState: { cookies: [], origins: [] } });

type Kind = 'word' | 'pdf';
const fileOf = async (kind: Kind, lines: readonly string[]): Promise<Uint8Array> => (kind === 'word' ? asWord(lines) : asPdf(lines));

async function choose(page: Page, role: 'original' | 'modified', kind: Kind, bytes: Uint8Array): Promise<void> {
  await page.locator(`#${role}`).setInputFiles({ name: `${role}.${kind === 'word' ? 'docx' : 'pdf'}`, mimeType: kind === 'word' ? DOCX : 'application/pdf', buffer: Buffer.from(bytes) });
}
async function compare(page: Page, original: Uint8Array, modified: Uint8Array, kinds: [Kind, Kind] = ['word', 'word']): Promise<string[]> {
  const errors: string[] = [];
  page.on('pageerror', (error) => errors.push(error.message));
  page.on('console', (message) => void (message.type() === 'error' && errors.push(message.text())));
  await page.goto('/app');
  await choose(page, 'original', kinds[0], original);
  await choose(page, 'modified', kinds[1], modified);
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  return errors;
}
const row = (page: Page, words: string): Locator => page.locator('#insights-list > li > .rl-find', { hasText: words });
/** What is marked in the redline, and whether it can be seen between the bar on top and the foot of the window. */
const marked = (page: Page, name: 'rl-cur' | 'rl-here'): Promise<{ text: string; page: string; inSight: boolean }[]> =>
  page.locator('#doc').evaluate((host, name) => Array.from(host.shadowRoot!.querySelectorAll<HTMLElement>(`.${name}`)).map((part) => {
    const box = part.getBoundingClientRect();
    return { text: part.textContent ?? '', page: part.closest<HTMLElement>('.page-box')!.dataset.page!, inSight: box.top > 60 && box.bottom < window.innerHeight };
  }), name);

for (const kinds of [['word', 'word'], ['pdf', 'pdf'], ['word', 'pdf'], ['pdf', 'word']] as [Kind, Kind][]) {
  test(`${kinds.join(' to ')}: the figures, terms and references that changed, each with its clause; pressing one goes there`, { tag: '@browser-only' }, async ({ page }) => {
    const errors = await compare(page, await fileOf(kinds[0], ORIGINAL), await fileOf(kinds[1], MODIFIED), kinds);
    await page.locator('#view-insights').click();
    const list = page.locator('#insights-list > li');
    // Between a Word file and a PDF the redline itself can mark a clause as rewritten; what is found follows the redline.
    const alike = kinds[0] === kinds[1];
    await expect(row(page, '30 June 2027')).toBeVisible();
    if (alike) {
      await expect(list).toHaveCount(4);
      await expect(page.locator('#insights-total')).toHaveText(String(4 + 3 + 2));
    }
    await expect(page.locator('#detail')).toBeHidden();

    const fee = row(page, '$75,000').first();
    await expect(fee.locator('.rl-del')).toHaveText('$50,000');
    await expect(fee.locator('.rl-ins')).toHaveText('$75,000');
    await expect(fee.locator('.rl-findclause')).toHaveText('Section 2 — Payment');
    const said = (await fee.locator('.rl-findpage').textContent())!;
    await fee.click();
    // A change: it becomes the current one, with its ring, its row in the list and its place in the counter.
    await expect(page.locator('.rl-main')).toHaveAttribute('data-view', 'page');
    await expect.poll(async () => (await marked(page, 'rl-cur')).some((one) => one.text.includes('75,000') && one.inSight)).toBe(true);
    expect(`Page ${(await marked(page, 'rl-cur'))[0]!.page}`).toBe(said);
    await expect(page.locator('.rl-change[aria-current="true"]')).toContainText('75,000');

    await page.locator('#view-insights').click();
    await page.locator('#insights-terms').click();
    await expect(list).toHaveCount(3);
    const gone = list.filter({ hasText: '“Key Person”' }).first();
    await expect(gone).toContainText('Definition deleted');
    await gone.getByRole('button', { name: /^Still used in \d places?$/ }).click();
    const usage = gone.locator('.rl-uses .rl-find', { hasText: 'keep the Key Person on the project' });
    await usage.click();
    // A clause that did not change: it is shown for a moment.
    await expect.poll(async () => (await marked(page, 'rl-here')).map((one) => [one.text.includes('keep the Key Person on the project'), one.inSight])).toEqual([[true, true]]);
    await expect.poll(async () => (await marked(page, 'rl-here')).length).toBe(0);

    // What was unfolded, and the part that was open, are as they were left.
    await page.locator('#view-insights').click();
    await expect(usage).toBeVisible();
    await page.locator('#insights-refs').click();
    if (alike) await expect(row(page, 'Section 6')).toContainText('Section 7 was renumbered to Section 6');
    await expect(row(page, 'Schedule B')).toContainText('No Schedule B was found');
    expect(errors).toEqual([]);
  });
}

test('the filters show one sort at a time, and Copy digest copies the figures as text', { tag: '@browser-only' }, async ({ page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write']);
  await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
  await page.locator('#view-insights').click();
  const list = page.locator('#insights-list > li');
  await expect(list).toHaveCount(4);
  const dates = page.locator('#insights-filters').getByRole('button', { name: /Dates/ });
  await dates.click();
  await expect(list).toHaveCount(1);
  await expect(page.locator('#insights-filters [aria-pressed="true"]')).toBeFocused();
  await dates.click();
  await expect(list).toHaveCount(4);

  await page.locator('#insights-copy').click();
  await expect(page.locator('#viewer-toast')).toHaveText('Digest copied');
  const digest = await page.evaluate(() => navigator.clipboard.readText());
  expect(digest).toContain('original.docx → modified.docx');
  expect(digest).toMatch(/Section 2 — Payment \(p\. 2\): \$50,000 → \$75,000/);
  expect(digest).toMatch(/31 December 2026 → 30 June 2027/);
  await page.locator('#insights-copy-all').click();
  await expect(page.locator('#viewer-toast')).toHaveText('All insights copied');
  expect(await page.evaluate(() => navigator.clipboard.readText())).toMatch(/Key Person[\s\S]*Section 7 was renumbered/);
});

test('clauses that Word numbers itself are found: only the new reference that leads nowhere is listed', { tag: '@browser-only' }, async ({ page }) => {
  const contract = (days: number): Promise<Uint8Array> => {
    const at = (level: number, text: string, heading?: (typeof HeadingLevel)[keyof typeof HeadingLevel]): Paragraph => new Paragraph({ text, heading, numbering: { reference: 'clauses', level } });
    return Packer.toBuffer(new Document({
      numbering: { config: [{ reference: 'clauses', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.' }, { level: 1, format: LevelFormat.DECIMAL, text: '%1.%2' }, { level: 2, format: LevelFormat.LOWER_LETTER, text: '(%3)' }] }] },
      sections: [{ children: [
        at(0, 'Definitions', HeadingLevel.HEADING_1), at(1, 'Words have their usual meaning.'),
        at(0, 'PAYMENT'), at(1, `The Customer shall pay each invoice within ${days} days:`), at(2, 'in pounds; and'), at(2, 'without set-off.'),
        at(1, `Interest runs under clause 2.1, clause 2.1(b) and clause 1, but not under clause ${days === 30 ? 2 : 9}.`),
      ] }],
    })).then((buffer) => new Uint8Array(buffer));
  };
  await compare(page, await contract(30), await contract(45));
  await page.locator('#view-insights').click();
  await expect(row(page, '45 days').locator('.rl-findclause')).toHaveText('Section 2.1');
  await page.locator('#insights-refs').click();
  await expect(page.locator('#insights-list > li')).toHaveCount(1);
  await expect(page.locator('#insights-list')).toContainText('No Clause 9 was found');
});

for (const kind of ['word', 'pdf'] as Kind[]) {
  test(`${kind}: the same sentence in three clauses is three findings, each with its own page and place`, { tag: '@browser-only' }, async ({ page }) => {
    const filler = Array.from({ length: 14 }, (_, i) => `Point ${'abcdefghijklmn'[i]} is recorded here so that this clause fills a page of its own, and nothing in it touches the remainder of this Agreement or the advice that each party has taken before signing it.`);
    const contract = (hall: string): string[] => ['AGREEMENT', '1. Place', `The parties meet in the ${hall} hall.`, ...['2. Payment', '3. Term', '4. Liability'].flatMap((title) => [title, 'This clause is subject to Schedule 9.', ...filler])];
    // The schedule they name is taken out.
    await compare(page, await fileOf(kind, [...contract('large'), 'Schedule 9', 'The hall has forty seats.']), await fileOf(kind, contract('small')), [kind, kind]);
    await page.locator('#view-insights').click();
    await page.locator('#insights-refs').click();
    const rows = page.locator('#insights-list > li > .rl-find');
    await expect(rows).toHaveCount(3);
    await expect(rows.locator('.rl-findclause')).toHaveText(['Section 2 — Payment', 'Section 3 — Term', 'Section 4 — Liability']);
    const pages = await rows.locator('.rl-findpage').allTextContents();
    expect(new Set(pages).size).toBeGreaterThan(1);
    for (let i = 0; i < 3; i++) {
      await page.locator('#view-insights').click();
      await rows.nth(i).click();
      const at = await page.locator('#doc').evaluate((host) => {
        const all = Array.from(host.shadowRoot!.querySelectorAll<HTMLElement>('.page-box p, .page-box h2')).filter((one) => one.textContent!.includes('subject to Schedule 9'));
        const here = host.shadowRoot!.querySelector<HTMLElement>('.rl-here')!;
        return [all.indexOf(here), here.closest<HTMLElement>('.page-box')!.dataset.page];
      });
      expect(at).toEqual([i, pages[i]!.replace('Page ', '')]);
      expect((await marked(page, 'rl-cur')).length).toBe(0);
    }
  });
}

test('page numbers at the foot of the pages are not clauses, and a paragraph that runs over a page is read whole', { tag: '@browser-only' }, async ({ page }) => {
  const long = Array.from({ length: 170 }, (_, i) => `the matter of item ${'abcdefghijklmnopqrstuvwxyz'[i % 26]}`).join(', ');
  const contract = async (fee: string): Promise<Uint8Array> => new Uint8Array(await Packer.toBuffer(new Document({
    sections: [{
      footers: { default: new Footer({ children: [new Paragraph({ children: [new TextRun({ children: [PageNumber.CURRENT] })] })] }) },
      children: ['1. Definitions', `“Fee” means the ${fee === '$500' ? 'sum' : 'amount'} in clause 2.`, ...Array.from({ length: 6 }, () => `The Fee covers ${long}, and what else the Fee is for.`), '2. Payment', `The Fee is ${fee}.`].map((text) => new Paragraph(text)),
    }],
  })));
  await compare(page, await contract('$500'), await contract('$600'));
  await page.locator('#view-insights').click();
  await expect(row(page, '$600').locator('.rl-findclause')).toHaveText('Section 2 — Payment');
  const split = await page.locator('#doc').evaluate((host) => host.shadowRoot!.querySelectorAll('.page-box p[data-fragment-index]:not([data-fragment-index="0"])').length);
  expect(split).toBeGreaterThan(0);
  // Six paragraphs that name it at both ends, and the clause that sets it.
  await page.locator('#insights-terms').click();
  await expect(page.locator('.rl-findmore')).toHaveText('Used in 7 other places');
});

test('Word counts the clauses: a clause taken out makes the references to those after it wrong, and what was never there is kept apart', { tag: '@browser-only' }, async ({ page }) => {
  const contract = async (titles: string[]): Promise<Uint8Array> => new Uint8Array(await Packer.toBuffer(new Document({
    numbering: { config: [{ reference: 'clauses', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.' }, { level: 1, format: LevelFormat.DECIMAL, text: '%1.%2' }] }] },
    sections: [{ children: titles.flatMap((title) => [
      new Paragraph({ text: title, heading: HeadingLevel.HEADING_1, numbering: { reference: 'clauses', level: 0 } }),
      new Paragraph({ text: title === 'Services' ? 'The Services end under clause 4 or clause 3.1, and section 172 is not affected.' : `The parties agree on the ${title.toLowerCase()} as set out here.`, numbering: { reference: 'clauses', level: 1 } }),
    ]) }],
  })));
  await compare(page, await contract(['Services', 'Fees', 'Data', 'Term', 'Law']), await contract(['Services', 'Data', 'Term', 'Law']));
  await page.locator('#view-insights').click();
  await page.locator('#insights-refs').click();
  const rows = page.locator('#insights-list > li > .rl-find');
  await expect(rows.locator('.rl-findreason')).toHaveText([/^Old Clause 4 was renumbered to Clause 3 in this turn/, /^Old Clause 3\.1 was renumbered to Clause 2\.1 in this turn/]);
  await expect(rows.locator('.rl-findclause')).toHaveText(['Section 1.1', 'Section 1.1']);

  const more = page.locator('#insights-before .rl-findmore');
  await expect(more).toHaveText('1 more could not be checked');
  await expect(more).toHaveAttribute('aria-expanded', 'false');
  await expect(page.locator('#insights-before .rl-find')).toHaveCount(0);
  await more.click();
  await expect(more).toBeFocused();
  await expect(page.locator('#insights-before .rl-findnote')).toContainText('These rules found no such clause or schedule in either version.');
  await page.locator('#insights-before .rl-find', { hasText: 'Section 172' }).click();
  expect(await marked(page, 'rl-here')).toMatchObject([{ text: expect.stringContaining('section 172 is not affected'), inSight: true }]);
  // The other sorts have no such group.
  await page.locator('#view-insights').click();
  await page.locator('#insights-figures').click();
  await expect(more).toBeHidden();
});

test('nothing found is said in words; a new comparison starts afresh, on the view of the redline', { tag: '@browser-only' }, async ({ page }) => {
  const lines = ['NOTICE', 'The meeting takes place in the large hall.'];
  await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
  await page.locator('#view-insights').click();
  await expect(page.locator('#insights-total')).toHaveText('9');
  // On another view after a reload: Insights is a look at one comparison, not a way of reading.
  expect(await page.evaluate(() => localStorage.getItem('redline.view'))).not.toBe('insights');
  await choose(page, 'original', 'word', await asWord(lines));
  await expect(page.locator('#insights-total')).toBeEmpty();
  await choose(page, 'modified', 'word', await asWord(lines.map((line) => line.replace('large', 'small'))));
  await page.locator('#create').click();
  await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });
  await expect(page.locator('.rl-main')).toHaveAttribute('data-view', 'everything');
  await page.locator('#view-insights').click();
  await expect(page.locator('#insights-none')).toHaveText('No amounts, percentages, periods, dates or ratios were found among the changes.');
  await expect(page.locator('#insights-copy')).toBeDisabled();
  await expect(page.locator('#insights-copy-all')).toBeDisabled();
  await page.locator('#insights-refs').click();
  await expect(page.locator('#insights-none')).toHaveText('No cross-reference was found to be broken or renumbered by these changes.');
});

test('if the insights cannot be worked out it says so, and the redline and its downloads are as usual', { tag: '@browser-only' }, async ({ page }) => {
  await page.route(/legal-insights-adapter/, (route) => route.abort());
  await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
  await page.locator('#view-insights').click();
  await expect(page.locator('#insights-none')).toHaveText('The insights could not be worked out for this redline. The redline itself is not affected.');
  await page.locator('#export-open').click();
  await expect(page.locator('#download')).toBeEnabled();
});

test('from the list and from the keyboard, a change is still one step away', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
  await page.locator('#view-insights').click();
  await page.locator('.rl-change').nth(2).click();
  await expect(page.locator('.rl-main')).toHaveAttribute('data-view', 'page');
  await expect(page.locator('#change-counter')).toHaveText(/^3 \//);
  await expect.poll(async () => (await marked(page, 'rl-cur')).some((one) => one.inSight)).toBe(true);
});

test('after "changed pages", a clause on a page that was left out is still shown', { tag: '@browser-only' }, async ({ page }) => {
  await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
  await page.locator('#view-page').click();
  await page.locator('#pages-changed').click();
  await expect(page.locator('#pages-changed')).toHaveAttribute('aria-pressed', 'true');
  await page.locator('#view-insights').click();
  await page.locator('#insights-terms').click();
  const item = page.locator('#insights-list > li').filter({ hasText: '“Confidential Information”' }).first();
  await item.getByRole('button', { name: /^Used in/ }).click();
  await item.locator('.rl-uses .rl-find').first().click();
  await expect.poll(async () => (await marked(page, 'rl-here')).map((one) => one.inSight)).toEqual([true]);
});

test.describe('on a phone', () => {
  test.use({ viewport: { width: 390, height: 844 }, hasTouch: true });
  test('the four views and the findings fit, and a finding opens at its place', { tag: '@browser-only' }, async ({ page }) => {
    await compare(page, await asWord(ORIGINAL), await asWord(MODIFIED));
    await page.locator('#view-insights').click();
    for (const part of ['figures', 'terms', 'refs']) {
      await page.locator(`#insights-${part}`).click();
      await expect(page.locator('#insights-list > li').first()).toBeVisible();
      for (const width of [390, 340]) {
        await page.setViewportSize({ width, height: 844 });
        const outside = await page.locator('.rl-main').evaluate((main) => Array.from(main.querySelectorAll<HTMLElement>('.rl-views button, .rl-insights button, .rl-insights p')).filter((one) => one.offsetWidth && (one.getBoundingClientRect().right > window.innerWidth || one.scrollWidth > one.clientWidth + 1)).map((one) => one.textContent));
        expect(outside).toEqual([]);
      }
      await page.setViewportSize({ width: 390, height: 844 });
    }
    await row(page, 'Section 6').click();
    await expect.poll(async () => (await marked(page, 'rl-here')).map((one) => [one.text.startsWith('Subject to Section 6'), one.inSight])).toEqual([[true, true]]);
  });
});
