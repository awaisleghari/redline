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
  await page.route('https://appsforoffice.microsoft.com/**', (route) =>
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
});
