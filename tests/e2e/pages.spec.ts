/**
 * Browser tests of the landing page (/) and the docs (/docs, /docs/<article>).
 * The workspace is in compare.spec.ts.
 */
import { expect, test, type Page } from '@playwright/test';

function watchForErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(message.text());
  });
  page.on('pageerror', (error) => errors.push(error.message));
  return errors;
}

/** How many pages of the room are drawn, and where the wall stands. */
const roomOf = (page: Page): Promise<{ pages: number; painted: number; world: string }> =>
  page.locator('#room').evaluate((room) => {
    const sheets = Array.from(room.querySelectorAll<HTMLCanvasElement>('.room-page'));
    return { pages: sheets.length, painted: sheets.filter((sheet) => sheet.width > 100).length, world: room.querySelector<HTMLElement>('.room-world')!.style.transform };
  });
/** Walk to a part of the landing page's room: 0 is the start, 1 the end. */
const walkTo = (page: Page, part: number): Promise<void> =>
  page.evaluate((to) => {
    const story = document.getElementById('story')!;
    window.scrollTo(0, to * (story.offsetHeight - window.innerHeight));
  }, part);

test.describe('the landing page', { tag: '@browser-only' }, () => {
  test('opens in a room of 96 pages, says what redline does, and leads to the workspace and the docs', async ({ page, baseURL }) => {
    const errors = watchForErrors(page);
    const outside: string[] = [];
    page.on('request', (request) => {
      if (!request.url().startsWith(new URL(baseURL!).origin + '/') && !request.url().startsWith('data:')) outside.push(request.url());
    });
    await page.setViewportSize({ width: 1440, height: 900 });
    await page.goto('/');
    await expect(page).toHaveTitle('redline: see everything that changed');
    const icon = await page.locator('link[rel="icon"]').getAttribute('href');
    expect((await page.request.get(icon!)).headers()['content-type']).toContain('image/svg+xml');
    const headline = page.getByRole('heading', { level: 1 });
    await expect(headline).toHaveText('See everything that changed.');
    await expect(headline).toHaveCSS('font-family', /Mona Sans/);
    await expect(page.getByRole('img', { name: 'redline' })).toBeVisible();
    await expect.poll(async () => (await roomOf(page)).painted, { timeout: 15_000 }).toBeGreaterThan(30);
    expect((await roomOf(page)).pages).toBe(96);
    expect(await page.evaluate(() => document.fonts.check("400 60px 'Mona Sans'") && document.fonts.check("400 14px 'Source Serif 4'"))).toBe(true);
    const start = page.getByRole('link', { name: 'Compare two drafts' });
    await start.focus();
    await expect(start).toHaveCSS('outline-color', 'rgb(244, 241, 238)');
    expect(outside).toEqual([]);
    expect(errors).toEqual([]);

    await start.click();
    await expect(page).toHaveURL(/\/app$/);
    await expect(page.getByRole('heading', { name: 'Bring two drafts.' })).toBeVisible();
    // The workspace's logo leads back.
    await page.getByRole('link', { name: 'redline home' }).click();
    await expect(page).toHaveURL(/\/$/);
    await page.getByRole('link', { name: 'Documentation' }).first().click();
    await expect(page).toHaveURL(/\/docs$/);
    await expect(page.getByRole('heading', { level: 1, name: 'Overview' })).toBeVisible();
  });

  test('scrolling walks through the room: the words step aside for an open page and come back; then the changes light; then the workspace arrives', async ({ page }) => {
    await page.setViewportSize({ width: 1440, height: 900 });
    await page.goto('/');
    await expect.poll(async () => (await roomOf(page)).painted, { timeout: 15_000 }).toBeGreaterThan(30);
    await walkTo(page, 0.28);
    const find = page.locator('#say-find');
    await expect(find).toBeVisible();
    await expect(page.locator('#say-open')).toBeHidden();
    // Open whichever page is under the middle of the window. No words may stand over it.
    await page.waitForTimeout(1500);
    const spot = await page.evaluate(() => {
      for (let y = 250; y < 480; y += 20) for (let x = 640; x < 820; x += 20) if (document.elementFromPoint(x, y)?.closest('.room-page')) return { x, y };
      return undefined;
    });
    await page.mouse.click(spot!.x, spot!.y);
    await expect(page.locator('#room')).toHaveAttribute('data-open', '');
    await expect(find).toBeHidden();
    await page.keyboard.press('Escape');
    await expect(find).toBeVisible();

    await walkTo(page, 0.57);
    await expect(page.locator('#say-lit')).toBeVisible();
    await expect(page.locator('#room')).toHaveAttribute('data-lit', '');
    await expect(page.locator('.room-page.is-changed')).toHaveCount(12);

    await walkTo(page, 0.98);
    await expect(page.locator('#sample-list button')).toHaveCount(12);
    await expect(page.locator('#detail-panel')).toBeVisible();
    await page.locator('#sample-list button', { hasText: 'Cap on liability' }).click();
    await expect(page.locator('#d-name')).toHaveText('Cap on liability');
    await expect(page.locator('.room-page.is-open')).toHaveAttribute('data-page', '73');
  });

  test('on a phone nothing scrolls sideways and the headline fits', async ({ page }) => {
    await page.setViewportSize({ width: 390, height: 844 });
    await page.goto('/');
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
    const headline = (await page.getByRole('heading', { level: 1 }).boundingBox())!;
    expect(headline.x).toBeGreaterThanOrEqual(0);
    expect(headline.x + headline.width).toBeLessThanOrEqual(390);
  });

  test('with reduced motion the room stands still', async ({ page }) => {
    await page.emulateMedia({ reducedMotion: 'reduce' });
    await page.goto('/');
    await expect.poll(async () => (await roomOf(page)).painted, { timeout: 15_000 }).toBeGreaterThan(30);
    const before = (await roomOf(page)).world;
    await page.waitForTimeout(800);
    expect((await roomOf(page)).world).toBe(before);
  });

  test('the light room is chosen with one button and remembered', async ({ page }) => {
    await page.goto('/');
    await expect(page.locator('body')).toHaveCSS('background-color', 'rgb(16, 19, 25)');
    await page.getByRole('button', { name: 'Switch to a light room' }).click();
    await expect(page.locator('body')).toHaveCSS('background-color', 'rgb(215, 215, 223)');
    await page.goto('/docs');
    await expect(page.locator('body')).toHaveCSS('background-color', 'rgb(215, 215, 223)');
    await page.getByRole('button', { name: 'Switch to a dark room' }).click();
    await expect(page.locator('body')).toHaveCSS('background-color', 'rgb(16, 19, 25)');
  });
});

const ARTICLES = [
  ['overview', 'get started', 'Overview'],
  ['quick-start', 'get started', 'Quick start'],
  ['reading-a-redline', 'get started', 'Reading a redline'],
  ['downloads', 'get started', 'Downloads'],
  ['supported-documents', 'reference', 'Supported documents'],
  ['keyboard-shortcuts', 'reference', 'Keyboard shortcuts'],
  ['word-and-outlook', 'reference', 'Word & Outlook add-in'],
] as const;
/** Written but not published yet (`hidden: yes`): the whole "how it works" section. */
const HIDDEN = [
  ['why-it-works-this-way', 'Why it works this way'],
  ['the-checks', 'The checks'],
  ['privacy', 'Privacy'],
] as const;

test('every logo and icon has an address made from its own drawing, so a new logo is never hidden by an old copy in a cache', { tag: '@browser-only' }, async ({ request }) => {
  const seen = new Set<string>();
  for (const path of ['/', '/docs', '/app', '/addin/', '/addin/dialog.html', '/404.html']) {
    const html = await (await request.get(path)).text();
    const drawings = [...html.matchAll(/(?:src|href)="([^"]+\.svg)"/g)].map((match) => match[1]!);
    expect(drawings.length, path).toBeGreaterThan(0);
    for (const drawing of drawings) {
      expect(drawing, path).toMatch(/^\/assets\/redline-[a-z-]+-[\w-]{8}\.svg$/);
      seen.add(drawing);
    }
  }
  for (const drawing of seen) {
    const answer = await request.get(drawing);
    expect(answer.headers()['content-type'], drawing).toContain('image/svg+xml');
    expect(await answer.text(), drawing).toContain('<svg');
  }
});

test('a shared link shows a title, a description and the picture, without running any script', { tag: '@browser-only' }, async ({ request }) => {
  // Link previews (WhatsApp, LinkedIn, X, iMessage…) read the page as sent, so the tags must be in the HTML itself.
  const tag = (html: string, key: string): string | undefined => new RegExp(`<meta (?:property|name)="${key}" content="([^"]*)"`).exec(html)?.[1];
  for (const [path, title] of [['/', 'redline: see everything that changed'], ['/docs', 'redline: docs'], ['/docs/quick-start', 'redline: docs'], ['/app', 'redline: workspace']] as const) {
    const html = await (await request.get(path)).text();
    expect(tag(html, 'og:title'), path).toBe(title);
    expect(tag(html, 'og:description')?.length, path).toBeGreaterThan(40);
    expect(tag(html, 'og:image'), path).toBe('https://useredline.dev/share-image-december-2026.jpg');
    expect(tag(html, 'og:url'), path).toMatch(/^https:\/\/useredline\.dev\//);
    expect(tag(html, 'twitter:card'), path).toBe('summary_large_image');
  }
  // The picture itself: served by the site, a JPEG, and small enough for WhatsApp (which drops large ones).
  const image = await request.get('/share-image-december-2026.jpg');
  expect(image.status()).toBe(200);
  expect(image.headers()['content-type']).toBe('image/jpeg');
  const bytes = await image.body();
  expect(bytes.length).toBeLessThan(300_000);
  // Width and height from the JPEG's frame header: 1200 × 630.
  let at = 2;
  while (at < bytes.length && !(bytes[at] === 0xff && bytes[at + 1]! >= 0xc0 && bytes[at + 1]! <= 0xc2)) at += 2 + bytes.readUInt16BE(at + 2);
  expect([bytes.readUInt16BE(at + 7), bytes.readUInt16BE(at + 5)]).toEqual([1200, 630]);
});

test.describe('the docs', { tag: '@browser-only' }, () => {
  test('every article has its own address, its place in the menu, and previous/next in menu order', async ({ page }) => {
    const errors = watchForErrors(page);
    await page.setViewportSize({ width: 1440, height: 900 });
    for (const [index, [slug, section, title]] of ARTICLES.entries()) {
      await page.goto(`/docs/${slug}`);
      await expect(page.getByRole('heading', { level: 1 })).toHaveText(title);
      await expect(page).toHaveTitle(`${title}: redline docs`);
      await expect(page.locator('#eyebrow')).toHaveText(section);
      await expect(page.locator('#crumb-section')).toHaveText(section);
      const current = page.locator('#docs-nav [aria-current="page"]');
      await expect(current).toHaveCount(1);
      await expect(current).toHaveText(new RegExp(`^${title}`, 'i'));
      await expect(page.locator('#crumb-title')).toHaveText((await current.locator('span').first().textContent())!);
      const previous = page.locator('#prev-article');
      const next = page.locator('#next-article');
      if (index === 0) await expect(previous).toBeHidden();
      else await expect(previous).toHaveAttribute('href', index === 1 ? '/docs' : `/docs/${ARTICLES[index - 1]![0]}`);
      if (index === ARTICLES.length - 1) await expect(next).toBeHidden();
      else await expect(next).toHaveAttribute('href', `/docs/${ARTICLES[index + 1]![0]}`);
      // "On this page" lists the article's headings; the first is marked.
      const toc = page.locator('#toc a');
      expect(await toc.count()).toBeGreaterThan(0);
      await expect(toc.first()).toHaveAttribute('aria-current', 'true');
      expect(await page.locator('#article-body h2, #article-body [data-toc]').count()).toBe(await toc.count());
    }
    expect(errors).toEqual([]);
  });

  test('moving between articles changes the address, returns to the top, and the back button works', async ({ page }) => {
    await page.setViewportSize({ width: 1440, height: 900 });
    await page.goto('/docs');
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Overview');
    await page.locator('#reader').evaluate((reader) => reader.scrollTo(0, 400));
    await page.locator('#docs-nav').getByRole('link', { name: 'downloads' }).click();
    await expect(page).toHaveURL(/\/docs\/downloads$/);
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Downloads');
    expect(await page.locator('#reader').evaluate((reader) => reader.scrollTop)).toBe(0);
    await page.locator('#next-article').click();
    await expect(page).toHaveURL(/\/docs\/supported-documents$/);
    await page.goBack();
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Downloads');
    await page.goBack();
    await expect(page).toHaveURL(/\/docs$/);
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Overview');
    // Out of the docs: the workspace, the source code, the landing page.
    await expect(page.getByRole('link', { name: 'Open redline' })).toHaveAttribute('href', '/app');
    await expect(page.getByRole('link', { name: 'Source', exact: true })).toHaveAttribute('href', 'https://github.com/awaisleghari/redline');
    await expect(page.getByRole('link', { name: 'source code' })).toHaveAttribute('href', 'https://github.com/awaisleghari/redline');
    await expect(page.getByRole('link', { name: 'redline home' })).toHaveAttribute('href', '/');
  });

  test('the hidden articles are nowhere: no menu entry, no address, no search result, and links to them are plain words', async ({ page }) => {
    await page.goto('/docs');
    await expect(page.locator('#docs-nav .rl-navtitle')).toHaveText(['get started', 'reference']);
    for (const [slug, title] of HIDDEN) {
      await expect(page.locator(`#docs-nav a[href="/docs/${slug}"]`)).toHaveCount(0);
      await expect(page.locator(`a[href="/docs/${slug}"]`)).toHaveCount(0);
      const reply = await page.request.get(`/docs/${slug}`);
      expect(await reply.text()).not.toContain('id="article-body"');
      await page.getByRole('combobox', { name: 'Search the docs' }).fill(title.toLowerCase());
      await expect(page.getByRole('listbox', { name: 'Search results' }).getByRole('option', { name: new RegExp(`^${title}`) })).toHaveCount(0);
    }
    // The overview's cards keep their words, but are no longer links; nor is "privacy" in its text.
    await page.getByRole('combobox', { name: 'Search the docs' }).fill('');
    await expect(page.locator('.doc-card')).toHaveCount(3);
    await expect(page.locator('a.doc-card')).toHaveCount(0);
    await expect(page.locator('.doc-card').nth(1)).toContainText('Paranoid by default');
    await expect(page.locator('#article-body')).toContainText('See privacy for the exact mechanics.');
    await page.goto('/docs/downloads');
    await expect(page.locator('#article-body a')).toHaveCount(0);
    await expect(page.locator('#article-body')).toContainText('in the checks.');
    // The last placeholder left in a published article is gone.
    await page.goto('/docs/supported-documents');
    await expect(page.locator('#article-body')).not.toContainText('[Confirm');
  });

  test('"on this page" follows the reader down the article, and a click scrolls to the heading', async ({ page }) => {
    await page.setViewportSize({ width: 1440, height: 700 });
    await page.goto('/docs/quick-start');
    const toc = page.locator('#toc a');
    await expect(toc).toHaveText(['Open the workspace', 'Drop in the original', 'Drop in the modified version', 'Run the comparison', 'Read the damage', 'Download your copy', 'Files with tracked changes']);
    await expect(toc.nth(0)).toHaveAttribute('aria-current', 'true');
    await toc.nth(2).click();
    await expect(toc.nth(2)).toHaveAttribute('aria-current', 'true');
    await expect(toc.nth(0)).not.toHaveAttribute('aria-current', 'true');
    await expect(page.getByRole('heading', { name: 'Drop in the modified version' })).toBeInViewport();
    await expect(page).toHaveURL(/\/docs\/quick-start$/);
    await page.locator('#reader').evaluate((reader) => reader.scrollTo(0, reader.scrollHeight));
    await expect(toc.nth(6)).toHaveAttribute('aria-current', 'true');
    await page.locator('#reader').evaluate((reader) => reader.scrollTo(0, 0));
    await expect(toc.nth(0)).toHaveAttribute('aria-current', 'true');
    // Narrower than 1240 px there is no such column.
    await page.setViewportSize({ width: 1100, height: 700 });
    await expect(page.locator('.rl-tocwrap')).toBeHidden();
  });

  test('search opens with Ctrl+K (⌘+K on a Mac) and finds articles by title and by text', async ({ page }) => {
    await page.goto('/docs');
    const search = page.getByRole('combobox', { name: 'Search the docs' });
    const hint = (await page.locator('#search-hint').textContent())!;
    expect(hint).toMatch(/^(Ctrl|⌘) K$/);
    await page.keyboard.press(hint.startsWith('⌘') ? 'Meta+K' : 'Control+K');
    await expect(search).toBeFocused();
    // By title.
    await search.fill('downloads');
    const results = page.getByRole('listbox', { name: 'Search results' });
    await expect(results.getByRole('option').first()).toContainText('Downloads');
    // By words that are only in an article's text.
    await search.fill('struck through');
    await expect(results.getByRole('option')).toHaveCount(1);
    await expect(results.getByRole('option')).toContainText('Reading a redline');
    await search.fill('zzzz');
    await expect(results).toContainText('Nothing found in the docs.');
    await search.fill('25 MB');
    await expect(results.getByRole('option').first()).toHaveAttribute('aria-selected', 'true');
    await page.keyboard.press('ArrowDown');
    await expect(results.getByRole('option').nth(1)).toHaveAttribute('aria-selected', 'true');
    const chosen = (await results.getByRole('option').nth(1).locator('.rl-resulttitle').textContent())!;
    await page.keyboard.press('Enter');
    await expect(page.getByRole('heading', { level: 1 })).toHaveText(chosen);
    await expect(results).toBeHidden();
    await expect(search).toHaveValue('');
    // Escape closes the list; a click on a result opens it.
    await search.fill('download');
    await page.keyboard.press('Escape');
    await expect(results).toBeHidden();
    await search.fill('accept or reject');
    await results.getByRole('option').first().click();
    await expect(page).toHaveURL(/\/docs\/downloads$/);
  });

  test('on a phone the menu folds into one button, cards and marks stack, and nothing scrolls sideways', async ({ page }) => {
    await page.setViewportSize({ width: 390, height: 844 });
    await page.goto('/docs');
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
    const toggle = page.getByRole('button', { name: 'All articles' });
    await expect(toggle).toHaveAttribute('aria-expanded', 'false');
    await expect(page.locator('#docs-nav')).toBeHidden();
    await expect(page.locator('.rl-crumb')).toBeHidden();
    // The three cards sit one above the other.
    const cards = await page.locator('.doc-card').evaluateAll((all) => all.map((card) => card.getBoundingClientRect().left));
    expect(new Set(cards).size).toBe(1);
    await toggle.click();
    await expect(toggle).toHaveAttribute('aria-expanded', 'true');
    await page.locator('#docs-nav').getByRole('link', { name: 'reading a redline' }).click();
    await expect(page).toHaveURL(/\/docs\/reading-a-redline$/);
    await expect(page.locator('#docs-nav')).toBeHidden();
    await expect(page.getByRole('heading', { level: 1 })).toHaveText('Reading a redline');
    expect(await page.evaluate(() => window.scrollY)).toBe(0);
    const row = page.locator('.doc-marks > div').first();
    expect(await row.evaluate((element) => getComputedStyle(element).gridTemplateColumns.split(' ').length)).toBe(1);
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true);
  });
});

test('the fonts and their licences are served from this site', { tag: '@browser-only' }, async ({ page }) => {
  for (const file of ['MonaSans-Variable.woff2', 'SourceSerif4-Variable.woff2', 'MonaSans-OFL.txt', 'SourceSerif4-OFL.txt']) {
    expect((await page.request.get(`/fonts/${file}`)).status(), file).toBe(200);
  }
});

test('both Office Add-In manifests are served as downloadable XML', { tag: '@browser-only' }, async ({ request }) => {
  for (const file of ['word-manifest.xml', 'outlook-manifest.xml']) {
    const reply = await request.get(`/addin/${file}`);
    expect(reply.status(), file).toBe(200);
    expect(await reply.text(), file).toContain('<OfficeApp');
  }
});
