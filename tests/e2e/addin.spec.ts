/**
 * Browser E2E tests for the Office Add-In (`/addin` Task Pane & `/addin/dialog` Viewer Dialog).
 * Runs fully offline against the production build (`@browser-only`) by intercepting
 * Microsoft's hosted `office.js` and exercising both Standalone and Mock Word Host flows.
 */
import { expect, test, type Page } from '@playwright/test';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import JSZip from 'jszip';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { buildPair, pairById } from '../fixtures/pairs';

function watchErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (msg) => {
    if (msg.type() === 'error') errors.push(msg.text());
  });
  page.on('pageerror', (err) => errors.push(err.message));
  return errors;
}

async function stubOfficeCdn(page: Page): Promise<void> {
  await page.route('https://officeapis.public.onecdn.static.microsoft/**', (route) =>
    route.fulfill({ status: 200, contentType: 'application/javascript', body: '/* stubbed office.js for offline E2E */' }),
  );
}

async function buildSimplePdf(text: string): Promise<Buffer> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const page = pdf.addPage([612, 792]);
  page.drawText(text, { x: 72, y: 700, size: 12, font });
  return Buffer.from(await pdf.save());
}

async function buildDocxWithMetadata(): Promise<Buffer> {
  const doc = new Document({
    creator: 'Confidential Partner',
    title: 'Internal Draft',
    description: 'Do not send externally',
    sections: [
      {
        children: [
          new Paragraph({
            children: [new TextRun('Master Services Agreement. The liability cap is $500,000.')],
          }),
        ],
      },
    ],
  });
  const base = await Packer.toBuffer(doc);
  const zip = await JSZip.loadAsync(base);
  const appXml = await zip.file('docProps/app.xml')?.async('string');
  if (appXml) {
    zip.file(
      'docProps/app.xml',
      appXml.replace('</Properties>', '<Company>Secret Law LLP</Company><Manager>Senior Partner</Manager></Properties>'),
    );
  }
  return zip.generateAsync({ type: 'nodebuffer' });
}

test.describe('Office Add-In (Word & Standalone)', { tag: '@browser-only' }, () => {
  // Override playwright.config.ts's default `redline.view` seed so we verify the Add-In writes nothing to browser storage.
  test.use({ storageState: { cookies: [], origins: [] } });

  test('standalone 320px Task Pane runs Word↔Word comparison, shows Summary/Checks/Insights, exports CSV, and persists nothing', async ({ page }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    await expect(page.locator('#host-badge')).toHaveText('Browser Preview');
    const pair = await buildPair(pairById('several-changes'));

    await page.locator('#addin-original').setInputFiles({
      name: 'original.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await page.locator('#addin-modified').setInputFiles({
      name: 'modified.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.modified),
    });

    await expect(page.locator('#addin-compare')).toBeEnabled();
    await page.locator('#addin-compare').click();

    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toContainText('independent checks passed');
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');

    // Switch to Checks tab
    await page.locator('#tab-btn-checks').click();
    await expect(page.locator('#tab-checks')).toBeVisible();
    await expect(page.locator('#checks-list')).toContainText('Passed');

    // Switch to Insights tab
    await page.locator('#tab-btn-insights').click();
    await expect(page.locator('#tab-insights')).toBeVisible();
    await expect(page.locator('#insights-content')).toContainText('Figures & Dates');

    // Export Issues List (.csv) from Summary tab
    await page.locator('#tab-btn-summary').click();
    const downloadPromise = page.waitForEvent('download');
    await page.locator('#export-issues-csv').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('redline-issues-list.csv');

    // Zero document persistence in browser storage
    const storageEntries = await page.evaluate(() => ({
      local: Object.fromEntries(Object.entries(window.localStorage)),
      session: Object.fromEntries(Object.entries(window.sessionStorage)),
    }));
    expect(storageEntries).toEqual({ local: {}, session: {} });
    expect(errors).toEqual([]);
  });

  test('standalone Task Pane runs Word↔PDF comparison and passes Checker', async ({ page }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    const origDoc = new Document({
      sections: [
        {
          children: [
            new Paragraph({ children: [new TextRun('Payment terms are net 30 days. Liability cap is $100,000.')] }),
          ],
        },
      ],
    });
    const origBytes = await Packer.toBuffer(origDoc);
    const modPdfBytes = await buildSimplePdf('Payment terms are net 45 days. Liability cap is $250,000.');

    await page.locator('#addin-original').setInputFiles({
      name: 'agreement-v1.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: origBytes,
    });
    await page.locator('#addin-modified').setInputFiles({
      name: 'agreement-v2.pdf',
      mimeType: 'application/pdf',
      buffer: modPdfBytes,
    });

    await expect(page.locator('#addin-compare')).toBeEnabled();
    await page.locator('#addin-compare').click();

    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');
    await expect(page.locator('#count-ins')).not.toHaveText('0');
    await expect(page.locator('#export-pdf')).toBeVisible();
    expect(errors).toEqual([]);
  });

  test('mock Word host auto-reads active doc (closing handle), opens full Viewer Dialog, steps & jumps insights, and invokes Open in Word', async ({ page, context }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    const pair = await buildPair(pairById('several-changes'));
    const modBase64 = Buffer.from(pair.modified).toString('base64');

    await page.addInitScript((b64) => {
      const state = {
        host: 'word' as const,
        createdDocuments: [] as string[],
        closeAsyncCalls: 0,
        documentApi: {
          url: 'https://firm.sharepoint.com/sites/deals/MSA%20v2.docx',
          getFileAsync(_fileType: string, _opts: { sliceSize?: number }, cb: (r: any) => void) {
            cb({
              status: 'succeeded',
              value: {
                sliceCount: 1,
                size: b64.length,
                getSliceAsync(_idx: number, sliceCb: (r: any) => void) {
                  sliceCb({ status: 'succeeded', value: { index: 0, size: b64.length, data: b64 } });
                },
                closeAsync(closeCb: (r: any) => void) {
                  state.closeAsyncCalls++;
                  closeCb({ status: 'succeeded', value: undefined });
                },
              },
            });
          },
        },
        wordApi: {
          async run(batch: (ctx: any) => Promise<void>) {
            await batch({
              application: {
                createDocument(docB64: string) {
                  state.createdDocuments.push(docB64);
                  return { open() {} };
                },
              },
              async sync() {},
            });
          },
        },
      };
      (window as any).__REDLINE_MOCK_OFFICE__ = state;
    }, modBase64);

    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    await expect(page.locator('#host-badge')).toHaveText('Microsoft Word');
    await expect(page.locator('#word-bar')).toBeVisible();
    await expect(page.locator('#title-modified')).toHaveText('MSA v2.docx');

    const closeCalls = await page.evaluate(() => (window as any).__REDLINE_MOCK_OFFICE__.closeAsyncCalls);
    expect(closeCalls).toBeGreaterThanOrEqual(1);

    await page.locator('#addin-original').setInputFiles({
      name: 'MSA v1.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');

    // Open full-width Viewer Dialog popup
    const popupPromise = context.waitForEvent('page');
    await page.locator('#open-viewer').click();
    const dialog = await popupPromise;
    await stubOfficeCdn(dialog);
    await dialog.waitForLoadState('domcontentloaded');

    await expect(dialog.locator('#dialog-controls')).toBeVisible({ timeout: 30_000 });
    await expect(dialog.locator('#dlg-open-word')).toBeVisible();

    // Verify rendered shadow-root pages exist
    await expect.poll(async () => dialog.locator('#dialog-doc').evaluate((host) => host.shadowRoot?.querySelectorAll('.page-box').length ?? 0), { timeout: 30_000 }).toBeGreaterThanOrEqual(2);

    // Toggle Changed pages and step changes
    await dialog.locator('#dlg-pages-changed').click();
    await expect(dialog.locator('#dlg-pages-changed')).toHaveAttribute('aria-pressed', 'true');
    await dialog.locator('#dlg-next').click();
    await expect(dialog.locator('#dlg-counter')).toHaveText(/^1 \/ \d+/);

    // Open Insights drawer
    await dialog.locator('#dlg-insights-toggle').click();
    await expect(dialog.locator('#dlg-insights-drawer')).toBeVisible();
    await expect(dialog.locator('#dlg-insights-content')).toContainText('Figures & Dates');

    // Click Open in Word inside Dialog → delegates back to Task Pane → Word.run createDocument
    await dialog.locator('#dlg-open-word').click();
    await expect(dialog.locator('#dialog-status')).toContainText('Opened in Microsoft Word', { timeout: 15_000 });

    const createdDocs: string[] = await page.evaluate(() => (window as any).__REDLINE_MOCK_OFFICE__.createdDocuments);
    expect(createdDocs).toHaveLength(1);
    const header = Buffer.from(createdDocs[0]!, 'base64').subarray(0, 2).toString('latin1');
    expect(header).toBe('PK');

    await dialog.close();
    expect(errors).toEqual([]);
  });

  test('mock Word host scrubs active document metadata, verifies 3 / 3 checks, and opens clean copy in Word', async ({ page }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    const dirtyDocx = await buildDocxWithMetadata();
    const dirtyBase64 = dirtyDocx.toString('base64');

    await page.addInitScript((b64) => {
      const state = {
        host: 'word' as const,
        createdDocuments: [] as string[],
        closeAsyncCalls: 0,
        documentApi: {
          url: 'https://firm.sharepoint.com/sites/deals/Client%20Draft.docx',
          getFileAsync(_fileType: string, _opts: { sliceSize?: number }, cb: (r: any) => void) {
            cb({
              status: 'succeeded',
              value: {
                sliceCount: 1,
                size: b64.length,
                getSliceAsync(_idx: number, sliceCb: (r: any) => void) {
                  sliceCb({ status: 'succeeded', value: { index: 0, size: b64.length, data: b64 } });
                },
                closeAsync(closeCb: (r: any) => void) {
                  state.closeAsyncCalls++;
                  closeCb({ status: 'succeeded', value: undefined });
                },
              },
            });
          },
        },
        wordApi: {
          async run(batch: (ctx: any) => Promise<void>) {
            await batch({
              application: {
                createDocument(docB64: string) {
                  state.createdDocuments.push(docB64);
                  return { open() {} };
                },
              },
              async sync() {},
            });
          },
        },
      };
      (window as any).__REDLINE_MOCK_OFFICE__ = state;
    }, dirtyBase64);

    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');
    await expect(page.locator('#title-modified')).toHaveText('Client Draft.docx');

    await page.locator('#scrub-run').click();
    await expect(page.locator('#scrub-result')).toBeVisible({ timeout: 30_000 });
    await expect(page.locator('#scrub-verdict')).toHaveText('3 / 3 checks passed — ready');
    await expect(page.locator('#scrub-verdict')).toHaveAttribute('data-passed', 'true');

    await page.locator('#scrub-open-word').click();
    await expect.poll(async () => page.evaluate(() => (window as any).__REDLINE_MOCK_OFFICE__.createdDocuments.length)).toBe(1);
    const created: string[] = await page.evaluate(() => (window as any).__REDLINE_MOCK_OFFICE__.createdDocuments);
    const cleanZip = await JSZip.loadAsync(Buffer.from(created[0]!, 'base64'));
    const cleanCore = await cleanZip.file('docProps/core.xml')?.async('string');
    expect(cleanCore ?? '').not.toContain('Confidential Partner');
    expect(errors).toEqual([]);
  });

  test('mock Outlook Read host flags cloud links and runs 1-click compare on 2 attachments', async ({ page, context }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    const pair = await buildPair(pairById('several-changes'));
    const origB64 = Buffer.from(pair.original).toString('base64');
    const modB64 = Buffer.from(pair.modified).toString('base64');

    await page.addInitScript(
      ({ orig, mod }) => {
        const contentMap: Record<string, string> = { 'att-1': orig, 'att-2': mod };
        (window as any).__REDLINE_MOCK_OFFICE__ = {
          host: 'outlook',
          outlookMode: 'read',
          mailboxItem: {
            attachments: [
              { id: 'att-1', name: 'MSA_v1.docx', size: orig.length, attachmentType: 'file' },
              { id: 'att-2', name: 'MSA_v2.docx', size: mod.length, attachmentType: 'file' },
              { id: 'att-cloud', name: 'SharePointDraft.docx', size: 0, attachmentType: 'cloud' },
            ],
            getAttachmentContentAsync(id: string, cb: (r: any) => void) {
              const content = contentMap[id];
              if (content) cb({ status: 'succeeded', value: { content, format: 'base64' } });
              else cb({ status: 'failed', value: { content: '', format: 'url' }, error: { message: 'Cloud link' } });
            },
          },
        };
      },
      { orig: origB64, mod: modB64 },
    );

    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    await expect(page.locator('#host-badge')).toHaveText('Microsoft Outlook');
    await expect(page.locator('#outlook-bar')).toBeVisible();
    await expect(page.locator('#outlook-attachments-list')).toContainText('OneDrive/SharePoint cloud link');
    await expect(page.locator('#outlook-compare-two')).toBeVisible();

    await page.locator('#outlook-compare-two').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');

    const popupPromise = context.waitForEvent('page');
    await page.locator('#open-viewer').click();
    const dialog = await popupPromise;
    await stubOfficeCdn(dialog);
    await expect(dialog.locator('#dialog-controls')).toBeVisible({ timeout: 30_000 });
    await dialog.close();
    expect(errors).toEqual([]);
  });

  test('mock Outlook Read host: loaded drafts are named sheets of paper, not more of the attachments panel', async ({ page }) => {
    await stubOfficeCdn(page);
    const pair = await buildPair(pairById('several-changes'));
    await page.addInitScript((content) => {
      const names = ['Example Co - Order Form.docx', 'Example Co - Services Agreement - First Draft.docx', 'Example Co - Services Agreement with Schedules and Data Processing Terms - Second Draft.docx'];
      (window as any).__REDLINE_MOCK_OFFICE__ = {
        host: 'outlook',
        outlookMode: 'read',
        mailboxItem: {
          attachments: names.map((name, i) => ({ id: `att-${i}`, name, size: content.length, attachmentType: 'file' })),
          getAttachmentContentAsync: (_id: string, cb: (r: any) => void) => cb({ status: 'succeeded', value: { content, format: 'base64' } }),
        },
      };
    }, Buffer.from(pair.original).toString('base64'));
    await page.setViewportSize({ width: 320, height: 900 });
    await page.goto('/addin');
    await page.getByRole('button', { name: 'Use as Original' }).nth(1).click();
    await page.getByRole('button', { name: 'Use as Modified' }).nth(2).click();
    await expect(page.locator('#title-modified')).toHaveAttribute('title', /Schedules and Data Processing Terms - Second Draft\.docx$/);
    await expect(page.getByRole('button', { name: /^Original\s*Example Co - Services Agreement - First/ })).toBeVisible();
    await expect(page.getByRole('button', { name: /^Modified\s*Example Co - Services Agreement with/ })).toBeVisible();

    const seen = await page.evaluate(() => {
      const light = (colour: string): number => {
        const [r, g, b] = colour.match(/[\d.]+/g)!.slice(0, 3).map((v) => { const c = Number(v) / 255; return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4; });
        return 0.2126 * r! + 0.7152 * g! + 0.0722 * b!;
      };
      const ratio = (a: string, b: string): number => { const [x, y] = [light(a), light(b)].sort((m, n) => n - m); return (x! + 0.05) / (y! + 0.05); };
      const panel = getComputedStyle(document.getElementById('outlook-bar')!).backgroundColor;
      return ['original', 'modified'].map((role) => {
        const slot = document.getElementById(`pick-${role}`)!;
        const style = getComputedStyle(slot);
        return { toPanel: ratio(style.backgroundColor, panel), words: ratio(style.color, style.backgroundColor), fits: slot.scrollWidth <= slot.clientWidth };
      });
    });
    for (const slot of seen) {
      expect(slot.toPanel).toBeGreaterThan(7);
      expect(slot.words).toBeGreaterThan(7);
      expect(slot.fits).toBe(true);
    }

    // Room to breathe: a sheet's own button stands clear of it, and everything else stands further off.
    const box = async (id: string): Promise<{ top: number; bottom: number }> => { const b = (await page.locator(id).boundingBox())!; return { top: b.y, bottom: b.y + b.height }; };
    for (const [role, next] of [['original', '#addin-swap'], ['modified', '#addin-compare']] as const) {
      const [sheet, button, after] = [await box(`#pick-${role}`), await box(`#browse-${role}`), await box(next)];
      expect(button.top - sheet.bottom, role).toBeGreaterThanOrEqual(12);
      expect(after.top - button.bottom, role).toBeGreaterThan(button.top - sheet.bottom);
    }

    // A file from the computer: a pill like "Use as Original", big enough to press, that shows where the keyboard is.
    const pill = page.locator('#browse-original');
    const use = page.getByRole('button', { name: 'Use as Original' }).first();
    const fill = (node: Element): string => getComputedStyle(node).backgroundColor;
    expect(await pill.evaluate(fill)).toBe(await use.evaluate(fill));
    expect((await pill.boundingBox())!.height).toBeGreaterThanOrEqual(44);
    await expect(pill).toHaveCSS('outline-style', 'none');
    await page.locator('#pick-original').focus();
    await page.keyboard.press('Shift+Tab');
    await expect(page.locator('#addin-original')).toBeFocused();
    await expect(pill).toHaveCSS('outline-style', 'solid');
  });

  test('mock Outlook Read host auto-loads single attachment into Modified slot', async ({ page }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    const pair = await buildPair(pairById('several-changes'));
    const modB64 = Buffer.from(pair.modified).toString('base64');

    await page.addInitScript((mod) => {
      (window as any).__REDLINE_MOCK_OFFICE__ = {
        host: 'outlook',
        outlookMode: 'read',
        mailboxItem: {
          attachments: [{ id: 'only-1', name: 'Counterparty_Rev.docx', size: mod.length, attachmentType: 'file' }],
          getAttachmentContentAsync(_id: string, cb: (r: any) => void) {
            cb({ status: 'succeeded', value: { content: mod, format: 'base64' } });
          },
        },
      };
    }, modB64);

    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    await expect(page.locator('#outlook-bar')).toBeVisible();
    await expect(page.locator('#title-modified')).toHaveText('Counterparty_Rev.docx');
    await expect(page.locator('#browse-original')).toHaveText('Choose Original from computer');
    await expect(page.locator('#browse-modified')).toHaveText('Replace Modified from computer');

    await page.locator('#addin-original').setInputFiles({
      name: 'PriorDraft.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await expect(page.locator('#browse-original')).toHaveText('Replace Original from computer');
    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');
    expect(errors).toEqual([]);
  });

  test('mock Outlook Read host with 3 attachments supports mixing an email attachment with a local computer file', async ({ page }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    const pair = await buildPair(pairById('several-changes'));
    const modB64 = Buffer.from(pair.modified).toString('base64');

    await page.addInitScript((mod) => {
      (window as any).__REDLINE_MOCK_OFFICE__ = {
        host: 'outlook',
        outlookMode: 'read',
        mailboxItem: {
          attachments: [
            { id: 'a1', name: 'Form17.docx', size: mod.length, attachmentType: 'file' },
            { id: 'a2', name: 'Resolutions.docx', size: mod.length, attachmentType: 'file' },
            { id: 'a3', name: 'Counterparty_Modified.docx', size: mod.length, attachmentType: 'file' },
          ],
          getAttachmentContentAsync(_id: string, cb: (r: any) => void) {
            cb({ status: 'succeeded', value: { content: mod, format: 'base64' } });
          },
        },
      };
    }, modB64);

    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    await expect(page.locator('#outlook-status')).toContainText('choose a file from your computer below');
    await expect(page.locator('#browse-original')).toHaveText('Choose Original from computer');
    await expect(page.locator('#browse-modified')).toHaveText('Choose Modified from computer');

    // Pick 3rd email attachment as Modified, and load Original from local computer.
    await page.locator('.rl-addin-att-item').nth(2).getByRole('button', { name: 'Use as Modified' }).click();
    await expect(page.locator('#title-modified')).toHaveText('Counterparty_Modified.docx');
    await expect(page.locator('#browse-modified')).toHaveText('Replace Modified from computer');

    await page.locator('#addin-original').setInputFiles({
      name: 'Local_Original.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await expect(page.locator('#title-original')).toHaveText('Local_Original.docx');
    await expect(page.locator('#browse-original')).toHaveText('Replace Original from computer');

    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');
    expect(errors).toEqual([]);
  });

  test('mock Outlook Compose host attaches verified Static Redline, Issues List CSV, and Scrubbed Clean Copy to draft', async ({ page }) => {
    const errors = watchErrors(page);
    await stubOfficeCdn(page);
    const pair = await buildPair(pairById('several-changes'));
    const dirtyDocx = await buildDocxWithMetadata();

    await page.addInitScript(() => {
      const state = {
        host: 'outlook' as const,
        outlookMode: 'compose' as const,
        attachedFiles: [] as Array<{ name: string; base64: string }>,
        mailboxItem: {
          getAttachmentsAsync(cb: (r: any) => void) {
            cb({ status: 'succeeded', value: [] });
          },
          addFileAttachmentFromBase64Async(
            base64: string,
            name: string,
            _opts: { isInline?: boolean },
            cb: (r: any) => void,
          ) {
            state.attachedFiles.push({ name, base64 });
            cb({ status: 'succeeded', value: `att-${state.attachedFiles.length}` });
          },
        },
      };
      (window as any).__REDLINE_MOCK_OFFICE__ = state;
    });

    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');
    await expect(page.locator('#host-badge')).toHaveText('Microsoft Outlook (Compose)');
    // Nothing runs past the edge of the narrow pane.
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(320);

    await page.locator('#addin-original').setInputFiles({
      name: 'v1.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await page.locator('#addin-modified').setInputFiles({
      name: 'v2.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.modified),
    });
    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#outlook-attach-actions')).toBeVisible();

    await page.locator('#attach-static-email').click();
    await expect(page.locator('#outlook-attach-status')).toContainText('Attached "redline-static.docx"');

    await page.locator('#attach-issues-csv-email').click();
    await expect(page.locator('#outlook-attach-status')).toContainText('Attached "redline-issues-list.csv"');

    // Scrub dirty doc and attach verified clean copy
    await page.locator('#addin-modified').setInputFiles({
      name: 'client-dirty.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: dirtyDocx,
    });
    await page.locator('#scrub-run').click();
    await expect(page.locator('#scrub-verdict')).toHaveText('3 / 3 checks passed — ready', { timeout: 30_000 });
    await expect(page.locator('#scrub-attach-email')).toBeVisible();
    await page.locator('#scrub-attach-email').click();
    await expect(page.locator('#scrub-attach-status')).toContainText('clean.docx');

    const attached: Array<{ name: string; base64: string }> = await page.evaluate(
      () => (window as any).__REDLINE_MOCK_OFFICE__.attachedFiles,
    );
    expect(attached.map((a) => a.name)).toEqual([
      'redline-static.docx',
      'redline-issues-list.csv',
      'client-dirty-clean.docx',
    ]);
    expect(Buffer.from(attached[0]!.base64, 'base64').subarray(0, 2).toString('latin1')).toBe('PK');
    expect(Buffer.from(attached[1]!.base64, 'base64').toString('utf8')).toContain('Item');
    expect(Buffer.from(attached[2]!.base64, 'base64').subarray(0, 2).toString('latin1')).toBe('PK');
    expect(errors).toEqual([]);
  });

  test('normal /addin comparison and Viewer Dialog load /docx-wasm/ and make zero /wasm/ requests', async ({ page, context }) => {
    const errors = watchErrors(page);
    const rustRequests: string[] = [];
    const wasmRequests: string[] = [];
    page.on('request', (req) => {
      if (req.url().includes('/docx-wasm/')) rustRequests.push(req.url());
      if (req.url().includes('/wasm/')) wasmRequests.push(req.url());
    });
    context.on('request', (req) => {
      if (req.url().includes('/wasm/')) wasmRequests.push(req.url());
    });
    await stubOfficeCdn(page);
    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    const pair = await buildPair(pairById('several-changes'));
    await page.locator('#addin-original').setInputFiles({
      name: 'original.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await page.locator('#addin-modified').setInputFiles({
      name: 'modified.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.modified),
    });
    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');

    const popupPromise = context.waitForEvent('page');
    await page.locator('#open-viewer').click();
    const dialog = await popupPromise;
    await stubOfficeCdn(dialog);
    await dialog.waitForLoadState('domcontentloaded');
    await expect.poll(
      async () => dialog.locator('#dialog-doc').evaluate((host) => host.shadowRoot?.querySelectorAll('.page-box').length ?? 0),
      { timeout: 30_000 },
    ).toBeGreaterThanOrEqual(2);
    await expect(dialog.locator('#dialog-banner')).toBeHidden();
    await dialog.close();

    expect(rustRequests.length).toBeGreaterThan(0);
    expect(wasmRequests).toEqual([]);
    expect(errors).toEqual([]);
  });

  test('forced Rust failure on /addin lazily loads docxodus and still produces a checked redline', async ({ page }) => {
    const wasmRequests: string[] = [];
    page.on('request', (req) => {
      if (req.url().includes('/wasm/_framework/')) wasmRequests.push(req.url());
    });
    await stubOfficeCdn(page);
    await page.route('**/docx-wasm/**', (route) => route.abort());
    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    const pair = await buildPair(pairById('several-changes'));
    await page.locator('#addin-original').setInputFiles({
      name: 'original.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await page.locator('#addin-modified').setInputFiles({
      name: 'modified.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.modified),
    });
    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 90_000 });
    await expect(page.locator('#summary-verdict')).toHaveAttribute('data-passed', 'true');
    expect(wasmRequests.length).toBeGreaterThan(0);
  });

  test('Item 20: crashed viewer check in /addin Viewer Dialog keeps finished Rust pages visible with warning', async ({ page, context }) => {
    const wasmRequests: string[] = [];
    page.on('request', (req) => {
      if (req.url().includes('/wasm/')) wasmRequests.push(req.url());
    });
    context.on('request', (req) => {
      if (req.url().includes('/wasm/')) wasmRequests.push(req.url());
    });
    await stubOfficeCdn(page);
    await page.setViewportSize({ width: 320, height: 760 });
    await page.goto('/addin');

    const pair = await buildPair(pairById('several-changes'));
    await page.locator('#addin-original').setInputFiles({
      name: 'original.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.original),
    });
    await page.locator('#addin-modified').setInputFiles({
      name: 'modified.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: Buffer.from(pair.modified),
    });
    await page.locator('#addin-compare').click();
    await expect(page.locator('#results-section')).toBeVisible({ timeout: 60_000 });

    await context.addInitScript(() => {
      const orig = Worker.prototype.postMessage;
      Worker.prototype.postMessage = function (this: Worker, msg: unknown, ...rest: unknown[]) {
        if (msg && typeof msg === 'object' && (msg as { type?: string }).type === 'check-viewer') {
          const id = (msg as { id?: number }).id;
          queueMicrotask(() => {
            this.dispatchEvent(new MessageEvent('message', { data: { type: 'check-crashed', id, message: 'simulated dialog check crash' } }));
          });
          return;
        }
        return (orig as (this: Worker, m: unknown, ...r: unknown[]) => void).call(this, msg, ...rest);
      };
    });

    const popupPromise = context.waitForEvent('page');
    await page.locator('#open-viewer').click();
    const dialog = await popupPromise;
    await stubOfficeCdn(dialog);
    await dialog.waitForLoadState('domcontentloaded');
    await expect(dialog.locator('#dialog-doc')).toHaveAttribute('data-viewer-engine', 'rust', { timeout: 30_000 });
    await expect(dialog.locator('#dialog-doc')).toHaveAttribute('data-viewer-checked', 'warn');
    await expect(dialog.locator('#dialog-banner')).toBeVisible();
    const pageCount = await dialog.locator('#dialog-doc').evaluate((host) => host.shadowRoot?.querySelectorAll('.page-box').length ?? 0);
    expect(pageCount).toBeGreaterThanOrEqual(2);
    await dialog.close();
    expect(wasmRequests).toEqual([]);
  });
});
