/**
 * End-to-end browser tests for Phase 1 (PDF-to-PDF, Word-to-PDF, local OCR, visual diff,
 * Dual Interactive Viewer, 4 local browser exports, cancel recovery, and Word-to-Word reset).
 */
import { expect, test, type Page } from '@playwright/test';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { initialize } from 'docxodus/core';
import { readFile } from 'node:fs/promises';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { unzip } from '../../src/common/zip';
import { produceTrackedChanges } from '../../src/producer/produce';
import { PAIR_SPECS, buildPair } from '../fixtures/pairs';

const PDF_MIME = 'application/pdf';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function watchConsoleErrors(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (msg) => {
    if (msg.type() === 'error') errors.push(msg.text());
  });
  page.on('pageerror', (err) => errors.push(err.message));
  return errors;
}

async function uploadSlot(
  page: Page,
  role: 'original' | 'modified',
  name: string,
  mimeType: string,
  bytes: Uint8Array | Buffer,
): Promise<void> {
  await page.locator(`#${role}`).setInputFiles({
    name,
    mimeType,
    buffer: Buffer.from(bytes),
  });
  await expect(page.locator(`#file-${role}`)).toBeVisible();
}

async function pickPhase1Format(
  page: Page,
  format: 'pdf' | 'pdf-changed' | 'pdf-annotated' | 'static' | 'tracked',
): Promise<void> {
  await page.locator('#download-more').click();
  await page.locator(`#download-menu [data-format="${format}"]`).click();
  await expect(page.locator('#download-menu')).toBeHidden();
  await expect(page.locator('#download')).toHaveAttribute('data-format', format);
}

async function downloadPhase1(
  page: Page,
  format: 'pdf' | 'pdf-changed' | 'pdf-annotated' | 'static',
): Promise<{ name: string; bytes: Uint8Array }> {
  if ((await page.locator('#download').getAttribute('data-format')) !== format) {
    await pickPhase1Format(page, format);
  }
  const downloadPromise = page.waitForEvent('download', { timeout: 60_000 });
  await page.locator('#download').click();
  const dl = await downloadPromise;
  return {
    name: dl.suggestedFilename(),
    bytes: new Uint8Array(await readFile(await dl.path())),
  };
}

async function buildBornDigitalPair(): Promise<{ original: Uint8Array; modified: Uint8Array }> {
  const buildOne = async (clause11: string, footnote1: string): Promise<Uint8Array> => {
    const doc = await PDFDocument.create();
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const bold = await doc.embedFont(StandardFonts.HelveticaBold);

    const p1 = doc.addPage([595, 842]);
    p1.drawText('ACME CORPORATION SERVICES AGREEMENT', { x: 72, y: 808, size: 9, font });
    p1.drawText('Article 1. Services and Liability', { x: 72, y: 748, size: 13, font: bold });
    p1.drawText(clause11, { x: 72, y: 720, size: 11, font, maxWidth: 451, lineHeight: 16 });
    p1.drawText('1.2 Quality Standard. All deliverables shall conform to industry benchmarks.', {
      x: 72,
      y: 668,
      size: 11,
      font,
      maxWidth: 451,
      lineHeight: 16,
    });
    p1.drawText(footnote1, { x: 72, y: 84, size: 9.5, font });
    p1.drawText('Confidential — Acme Corporation', { x: 72, y: 32, size: 9, font });

    const p2 = doc.addPage([595, 842]);
    p2.drawText('ACME CORPORATION SERVICES AGREEMENT', { x: 72, y: 808, size: 9, font });
    p2.drawText('Article 2. General Provisions', { x: 72, y: 748, size: 13, font: bold });
    p2.drawText(
      '2.1 Governing Law. This Agreement shall be governed by the laws of Ontario without regard to conflicts principles.',
      { x: 72, y: 720, size: 11, font, maxWidth: 451, lineHeight: 16 },
    );
    p2.drawText('Confidential — Acme Corporation', { x: 72, y: 32, size: 9, font });
    return doc.save();
  };

  const original = await buildOne(
    '1.1 Delivery Schedule. Provider shall deliver all software widgets within thirty (30) calendar days following written authorization from Client.',
    '1 Liability cap excludes gross negligence by either party.',
  );
  const modified = await buildOne(
    '1.1 Delivery Schedule. Provider shall deliver all priority software widgets within fifteen (15) business days following written authorization from Client.',
    '1 Liability cap excludes willful misconduct and gross negligence by either party.',
  );
  return { original, modified };
}

async function buildSimpleDocx(paragraphs: string[]): Promise<Uint8Array> {
  const doc = new Document({
    sections: [
      {
        children: paragraphs.map((text) => new Paragraph({ children: [new TextRun(text)] })),
      },
    ],
  });
  return new Uint8Array(await Packer.toBuffer(doc));
}

async function buildSimpleDigitalPdf(paragraphs: string[]): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([612, 792]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  let y = 700;
  for (const text of paragraphs) {
    page.drawText(text, { x: 72, y, size: 11, font, maxWidth: 468, lineHeight: 16 });
    y -= 42;
  }
  return doc.save();
}

async function makeScannedPagePng(
  page: Page,
  options: { heading: string; line: string; withSignature?: boolean },
): Promise<Uint8Array> {
  const base64 = await page.evaluate(
    ({ heading, line, withSignature }) => {
      const canvas = document.createElement('canvas');
      canvas.width = 1224;
      canvas.height = 1584;
      const ctx = canvas.getContext('2d')!;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.fillStyle = '#000000';
      ctx.font = 'bold 42px Liberation Sans, Arial, sans-serif';
      ctx.fillText(heading, 96, 260);
      ctx.font = '34px Liberation Sans, Arial, sans-serif';
      ctx.fillText(line, 96, 350);

      if (withSignature) {
        ctx.strokeStyle = '#0B1F4D';
        ctx.lineWidth = 10;
        ctx.lineCap = 'round';
        ctx.lineJoin = 'round';
        ctx.beginPath();
        ctx.moveTo(160, 960);
        ctx.bezierCurveTo(240, 860, 310, 1040, 410, 920);
        ctx.bezierCurveTo(470, 860, 520, 1020, 620, 930);
        ctx.stroke();
        ctx.lineWidth = 4;
        ctx.strokeRect(140, 850, 510, 190);
      }

      return canvas.toDataURL('image/png').split(',')[1]!;
    },
    options,
  );
  return Uint8Array.from(Buffer.from(base64, 'base64'));
}

async function buildMixedDigitalAndScannedPdf(
  page: Page,
  opts: {
    page1Lines: string[];
    scanHeading: string;
    scanLine: string;
    withSignature?: boolean;
  },
): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);

  const p1 = doc.addPage([612, 792]);
  let y = 700;
  for (const text of opts.page1Lines) {
    p1.drawText(text, { x: 72, y, size: 12, font, maxWidth: 468, lineHeight: 16 });
    y -= 44;
  }

  const pngBytes = await makeScannedPagePng(page, {
    heading: opts.scanHeading,
    line: opts.scanLine,
    withSignature: opts.withSignature,
  });
  const embedded = await doc.embedPng(pngBytes);
  const p2 = doc.addPage([612, 792]);
  p2.drawImage(embedded, { x: 0, y: 0, width: 612, height: 792 });
  return doc.save();
}

test.describe('Phase 1 PDF comparison workspace workflows (PR D Task 12)', () => {
  test('Scenario 1: born-digital PDF-to-PDF opens Flowing Redline, uses 0 B OCR, renders Original Pages, and downloads 4 local exports + report', async ({
    page,
    baseURL,
  }) => {
    const errors = watchConsoleErrors(page);
    const apiPosts: string[] = [];
    const ocrRequests: string[] = [];
    const externalUrls: string[] = [];
    const origin = new URL(baseURL!).origin;

    page.on('request', (req) => {
      const url = req.url();
      if (url.startsWith('blob:') || url.startsWith('data:')) return;
      if (!url.startsWith(origin + '/')) externalUrls.push(url);
      if (req.method() !== 'GET' && url.includes('/api/pdf')) apiPosts.push(`${req.method()} ${url}`);
      if (/\/ocr-models\/|\/ocr-wasm\/|\.onnx/.test(url)) ocrRequests.push(url);
    });

    const pair = await buildBornDigitalPair();
    await page.goto('/app');
    await uploadSlot(page, 'original', 'master-v1.pdf', PDF_MIME, pair.original);
    await uploadSlot(page, 'modified', 'master-v2.pdf', PDF_MIME, pair.modified);

    await expect(page.locator('#meta-original')).toContainText('original · pdf · 2 pages');
    await expect(page.locator('#meta-modified')).toContainText('modified · pdf · 2 pages');

    await page.locator('#create').click();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 90_000 });

    // Opens on Flowing Redline first with PDF-to-PDF UI
    await expect(page.locator('#view-mode-switch')).toBeVisible();
    await expect(page.locator('#view-flowing')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.locator('#view-original')).toHaveAttribute('aria-pressed', 'false');
    await expect(page.locator('#doc')).toBeVisible();
    await expect(page.locator('#doc .page-box')).toHaveCount(2);
    await expect(page.locator('#pdf-original-host')).toBeHidden();

    // Sidebar cards, checks header, and zero-upload footer copy
    await expect(page.locator('#card-formatting')).toBeHidden();
    await expect(page.locator('#card-visual')).toBeVisible();
    await expect(page.locator('#heading-pdfcompare')).toHaveText(
      'Verified Character & Visual Coverage (Layout Reconstructed)',
    );
    await expect(page.locator('#verdict-pdfcompare')).toHaveText('all passed');
    await expect(page.locator('.rl-foot')).toContainText(
      'Compared in your browser. Nothing is uploaded — all PDFs and OCR stay on your device. No AI is used.',
    );

    // Export menu shows the 4 Phase 1 local options and hides Word tracked-changes
    await page.locator('#download-more').click();
    await expect(page.locator('#download-menu [data-format="tracked"]')).toBeHidden();
    await expect(page.locator('#download-menu [data-format="pdf"]')).toBeVisible();
    await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeVisible();
    await expect(page.locator('#download-menu [data-format="pdf-annotated"]')).toBeVisible();
    await expect(page.locator('#download-menu [data-format="static"]')).toBeVisible();
    await expect(page.locator('#pdf-note')).toContainText('Nothing is sent to any server.');
    await page.keyboard.press('Escape');

    // Verify topbar legend never overlaps title/subtitle even at 980px width in Flowing mode
    const assertNoLegendOverlap = async () => {
      const overlap = await page.evaluate(() => {
        const leg = document.querySelector('.rl-legend')?.getBoundingClientRect();
        const title = document.querySelector('#viewer-title')?.getBoundingClientRect();
        const sub = document.querySelector('#viewer-subtitle')?.getBoundingClientRect();
        if (!leg || leg.width === 0) return false;
        const hits = (a: DOMRect, b: DOMRect | undefined) =>
          !!b && b.width > 0 && a.left < b.right && a.right > b.left && a.top < b.bottom && a.bottom > b.top;
        return hits(leg, title) || hits(leg, sub);
      });
      expect(overlap).toBe(false);
    };
    await assertNoLegendOverlap();
    await page.setViewportSize({ width: 980, height: 760 });
    await assertNoLegendOverlap();
    await page.setViewportSize({ width: 1280, height: 720 });

    // Zoom controls work on Flowing Redline
    const baseZoom = await page.locator('#doc').evaluate((el) => el.style.getPropertyValue('--rl-zoom'));
    await page.locator('#zoom-in').click();
    await expect(page.locator('#zoom-reset')).toHaveText('115%');
    const inZoom = await page.locator('#doc').evaluate((el) => el.style.getPropertyValue('--rl-zoom'));
    expect(Number(inZoom)).toBeGreaterThan(Number(baseZoom || '1') * 1.05);
    await page.locator('#zoom-reset').click();
    await expect(page.locator('#zoom-reset')).toHaveText('100%');

    // Click a Flowing Redline change span -> Inspect on Original Page pill stays inside viewport and switches to Original Pages
    const firstInsert = page.locator('#doc [data-chg].rl-ins').first();
    await firstInsert.scrollIntoViewIfNeeded();
    await firstInsert.click();
    const pill = page.locator('#doc .rl-inspect-pill');
    await expect(pill).toBeVisible();
    await expect(pill).toBeInViewport();
    await pill.click();

    await expect(page.locator('#view-original')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.locator('#pdf-original-host')).toBeVisible();
    await expect(page.locator('#doc')).toBeHidden();
    await expect(page.locator('#pdf-original-host .rl-pdf-spread')).toHaveCount(2);
    // Original Pages defaults to single-page layout with visual diff hidden when count is 0
    await expect(page.locator('#orig-layout-switch')).toBeVisible();
    await expect(page.locator('#orig-layout-single')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.locator('#visual-diff-switch')).toBeHidden();
    await assertNoLegendOverlap();
    await expect
      .poll(
        () =>
          page.locator('#pdf-original-host canvas').evaluateAll((els) =>
            els.filter((c) => (c as HTMLCanvasElement).width > 0 && (c as HTMLCanvasElement).height > 0).length,
          ),
        { timeout: 30_000 },
      )
      .toBeGreaterThan(0);
    await expect(page.locator('#pdf-original-host .rl-pdf-pagebox').first()).toHaveCSS(
      'aspect-ratio',
      /^595\s*\/\s*842$/,
    );

    // Real redline styling (transparent fill + double underline on .rl-hl-ins) and clickable deletion rail
    const insStyle = await page.locator('#pdf-original-host .rl-hl-ins').first().evaluate((el) => {
      const s = getComputedStyle(el);
      return { bg: s.backgroundColor, borderBottomStyle: s.borderBottomStyle };
    });
    expect(insStyle.bg).toBe('rgba(0, 0, 0, 0)');
    expect(insStyle.borderBottomStyle).toBe('double');
    await expect(page.locator('#pdf-original-host .rl-del-rail').first()).toBeVisible();

    // Zoom controls also work on Original Pages
    await page.locator('#zoom-in').click();
    await expect(page.locator('#zoom-reset')).toHaveText('115%');
    const origZoom = await page
      .locator('#pdf-original-host')
      .evaluate((el) => Number(el.style.getPropertyValue('--rl-orig-zoom')));
    expect(origZoom).toBeGreaterThan(1.1);
    await page.locator('#zoom-reset').click();

    // Side by side toggle shows Original + Modified tiles per spread
    await page.locator('#orig-layout-dual').click();
    await expect(page.locator('#orig-layout-dual')).toHaveAttribute('aria-pressed', 'true');
    await expect(page.locator('#pdf-original-host .rl-pdf-spread').first().locator('.rl-pdf-pagebox')).toHaveCount(2);
    await page.locator('#orig-layout-single').click();

    // Toggle All pages / Changed pages in Original view with loading/confirmation toast
    await page.locator('#pages-changed').click();
    await expect(page.locator('#pdf-original-host .rl-orig-gap')).toHaveCount(1);
    await expect(page.locator('#viewer-toast')).toContainText('Showing 1 of 2 changed pages');
    await page.locator('#pages-all').click();
    await expect(page.locator('#pdf-original-host .rl-orig-gap')).toHaveCount(0);

    // Download all 4 exports + check report locally
    const flowingPdf = await downloadPhase1(page, 'pdf');
    expect(flowingPdf.name).toBe('redline-flowing.pdf');
    expect(Buffer.from(flowingPdf.bytes.subarray(0, 5)).toString('ascii')).toBe('%PDF-');

    const changedPdf = await downloadPhase1(page, 'pdf-changed');
    expect(changedPdf.name).toBe('redline-changed-pages.pdf');
    expect(Buffer.from(changedPdf.bytes.subarray(0, 5)).toString('ascii')).toBe('%PDF-');

    const annotatedPdf = await downloadPhase1(page, 'pdf-annotated');
    expect(annotatedPdf.name).toBe('redline-annotated-original.pdf');
    expect(Buffer.from(annotatedPdf.bytes.subarray(0, 5)).toString('ascii')).toBe('%PDF-');

    const staticDocx = await downloadPhase1(page, 'static');
    expect(staticDocx.name).toBe('redline-static.docx');
    expect(Buffer.from(staticDocx.bytes.subarray(0, 2)).toString('ascii')).toBe('PK');
    expect((await unzip(staticDocx.bytes)).has('word/document.xml')).toBe(true);

    await page.locator('#checks-toggle').click();
    await expect(page.locator('#group-pdfcompare')).toBeVisible();
    await expect(page.locator('#group-changed')).toBeVisible();
    await expect(page.locator('#verdict-changed')).toHaveText('all passed');
    await expect(page.locator('#group-annotated')).toBeVisible();
    await expect(page.locator('#verdict-annotated')).toHaveText('all passed');
    const reportPromise = page.waitForEvent('download');
    await page.locator('#download-report').click();
    const reportFile = await reportPromise;
    expect(reportFile.suggestedFilename()).toBe('redline-check-report.txt');
    const reportText = new TextDecoder().decode(await readFile(await reportFile.path()));
    expect(reportText).toContain('Verification: Verified Character & Visual Coverage (Layout Reconstructed)');
    expect(reportText).toContain('All readable text from the original document was accounted for: passed');
    expect(reportText).toContain('Output: Annotated original PDF');

    expect(apiPosts).toEqual([]);
    expect(ocrRequests).toEqual([]);
    expect(externalUrls).toEqual([]);
    expect(errors).toEqual([]);
  });

  test('Scenario 2: Word-to-PDF, reversed PDF-to-Word with tracked changes, and encrypted PDF refusal', async ({
    page,
  }) => {
    const errors = watchConsoleErrors(page);
    const apiPosts: string[] = [];
    page.on('request', (req) => {
      if (req.method() !== 'GET' && req.url().includes('/api/pdf')) {
        apiPosts.push(`${req.method()} ${req.url()}`);
      }
    });

    await page.goto('/app');

    // Part A: Encrypted PDF refusal
    const fakeEncryptedPdf = Buffer.from(
      '%PDF-1.7\n1 0 obj << /Type /Catalog >> endobj\n2 0 obj << /Filter /Standard /Encrypt 2 0 R >> endobj\ntrailer << /Root 1 0 R /Encrypt 2 0 R >>\n%%EOF\n',
      'latin1',
    );
    await page.locator('#original').setInputFiles({
      name: 'locked.pdf',
      mimeType: PDF_MIME,
      buffer: fakeEncryptedPdf,
    });
    await expect(page.locator('#error-original')).toBeVisible();
    await expect(page.locator('#error-original')).toContainText('password-protected');
    await expect(page.locator('#error-original')).toContainText('unlocked PDF copy');

    // Part B: Word (.docx) -> PDF (.pdf)
    const origDocx = await buildSimpleDocx([
      'Article 1. Engagement. Client retains Advisor for strategic advisory services.',
      '1.1 Fee Cap. Total fees shall not exceed fifty thousand dollars.',
    ]);
    const modPdf = await buildSimpleDigitalPdf([
      'Article 1. Engagement. Client retains Advisor for strategic advisory services.',
      '1.1 Fee Cap. Total fees shall not exceed seventy-five thousand dollars.',
    ]);

    await uploadSlot(page, 'original', 'draft.docx', DOCX_MIME, origDocx);
    await uploadSlot(page, 'modified', 'signed.pdf', PDF_MIME, modPdf);
    await page.locator('#create').click();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 90_000 });

    await expect(page.locator('#card-formatting')).toBeHidden();
    await expect(page.locator('#card-visual')).toBeHidden();

    await page.locator('#view-original').click();
    await expect(page.locator('#visual-diff-switch')).toBeHidden();
    await expect(page.locator('#pdf-original-host .rl-word-strip').first()).toBeVisible();
    await expect
      .poll(
        () =>
          page.locator('#pdf-original-host canvas').evaluateAll((els) =>
            els.filter((c) => (c as HTMLCanvasElement).width > 0 && (c as HTMLCanvasElement).height > 0).length,
          ),
        { timeout: 30_000 },
      )
      .toBeGreaterThan(0);

    const wordPdfAnnotated = await downloadPhase1(page, 'pdf-annotated');
    expect(Buffer.from(wordPdfAnnotated.bytes.subarray(0, 5)).toString('ascii')).toBe('%PDF-');

    // Part C: Reversed PDF -> Word with native tracked changes
    await initialize();
    const altDocx = await buildSimpleDocx([
      'Article 1. Engagement. Client retains Advisor for legal and strategic advisory services.',
      '1.1 Fee Cap. Total fees shall not exceed sixty thousand dollars.',
    ]);
    const trackedDocx = await produceTrackedChanges(origDocx, altDocx);

    await page.locator('#new-redline').click();
    await uploadSlot(page, 'original', 'signed.pdf', PDF_MIME, modPdf);
    await uploadSlot(page, 'modified', 'counter.docx', DOCX_MIME, trackedDocx);
    await page.locator('#create').click();
    await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 90_000 });
    await expect(page.locator('#tracked-notice')).toBeVisible();
    await expect(page.locator('#tracked-notice-text')).toContainText(
      'The modified document already contained tracked changes',
    );
    await expect(page.locator('#verdict-pdfcompare')).toHaveText('all passed');

    expect(apiPosts).toEqual([]);
    expect(errors).toEqual([]);
  });

  test('Scenario 3: mixed digital + scanned page OCR + caching + visual-only signature navigation', async ({
    browser,
  }) => {
    const context = await browser.newContext();
    const page = await context.newPage();
    const errors = watchConsoleErrors(page);

    let ocrModelFetches = 0;
    page.on('request', (req) => {
      if (req.url().includes('/ocr-models/')) ocrModelFetches++;
    });

    try {
      await page.goto('/app');
      await page.evaluate(async () => {
        if (typeof caches !== 'undefined') await caches.delete('redline-ocr-models-v1');
      });

      // Cold run: page 1 digital text changed + page 2 scanned image with identical text + added signature stroke
      const coldOrig = await buildMixedDigitalAndScannedPdf(page, {
        page1Lines: [
          'Section 1.1 Delivery. Vendor shall ship 10 units on Monday under standard delivery terms.',
          'Section 1.2 Inspection. Buyer may inspect delivered inventory within ten business days.',
          'Section 1.3 Warranty. Seller warrants all components against manufacturing defects.',
          'Section 1.4 Payment. Undisputed invoices shall be settled within thirty calendar days.',
        ],
        scanHeading: 'EXECUTION PAGE SIGNATURES',
        scanLine: 'SIGNED BY AUTHORIZED OFFICER',
        withSignature: false,
      });
      const coldMod = await buildMixedDigitalAndScannedPdf(page, {
        page1Lines: [
          'Section 1.1 Delivery. Vendor shall ship 25 units on Tuesday under standard delivery terms.',
          'Section 1.2 Inspection. Buyer may inspect delivered inventory within ten business days.',
          'Section 1.3 Warranty. Seller warrants all components against manufacturing defects.',
          'Section 1.4 Payment. Undisputed invoices shall be settled within thirty calendar days.',
        ],
        scanHeading: 'EXECUTION PAGE SIGNATURES',
        scanLine: 'SIGNED BY AUTHORIZED OFFICER',
        withSignature: true,
      });

      await uploadSlot(page, 'original', 'mixed-orig.pdf', PDF_MIME, coldOrig);
      await uploadSlot(page, 'modified', 'mixed-mod.pdf', PDF_MIME, coldMod);

      await page.locator('#create').click();
      await expect(page.locator('#loading-ocr-notice')).toBeVisible({ timeout: 30_000 });
      await expect(page.locator('#loading-ocr-text')).toContainText('2 of 4 pages are scanned images');
      await expect(page.locator('#loading-progress-wrap')).toBeVisible({ timeout: 30_000 });
      await expect(page.locator('#create-countdown')).toContainText(/\d+s|left|almost done/, {
        timeout: 30_000,
      });
      await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 120_000 });

      expect(ocrModelFetches).toBeGreaterThan(0);
      await expect(page.locator('#ocr-visual-banner')).toBeVisible();
      await expect(page.locator('#banner-view-original')).toBeVisible();
      await page.locator('#banner-view-original').click();
      await expect(page.locator('#view-original')).toHaveAttribute('aria-pressed', 'true');
      await expect(page.locator('#visual-diff-switch')).toBeVisible();
      await expect(page.locator('#visual-diff-on')).toHaveAttribute('aria-pressed', 'true');
      await expect(page.locator('#visual-diff-label')).toContainText('non-text visuals');
      await expect(page.locator('#visual-diff-off')).toHaveText('hide visuals');

      // Warm run in same context: identical digital text & identical scanned text, wet-ink signature ONLY
      const warmOrig = await buildMixedDigitalAndScannedPdf(page, {
        page1Lines: [
          'Section 1.1 Execution. Both parties confirm the agreed commercial terms and schedules.',
          'Section 1.2 Compliance. Each party shall adhere to applicable statutory obligations.',
          'Section 1.3 Confidentiality. Proprietary disclosures remain protected after expiry.',
          'Section 1.4 Governing Law. This agreement is governed by the agreed jurisdiction.',
        ],
        scanHeading: 'EXECUTION PAGE SIGNATURES',
        scanLine: 'SIGNED BY AUTHORIZED OFFICER',
        withSignature: false,
      });
      const warmMod = await buildMixedDigitalAndScannedPdf(page, {
        page1Lines: [
          'Section 1.1 Execution. Both parties confirm the agreed commercial terms and schedules.',
          'Section 1.2 Compliance. Each party shall adhere to applicable statutory obligations.',
          'Section 1.3 Confidentiality. Proprietary disclosures remain protected after expiry.',
          'Section 1.4 Governing Law. This agreement is governed by the agreed jurisdiction.',
        ],
        scanHeading: 'EXECUTION PAGE SIGNATURES',
        scanLine: 'SIGNED BY AUTHORIZED OFFICER',
        withSignature: true,
      });

      const fetchesBeforeWarm = ocrModelFetches;
      await page.locator('#new-redline').click();
      await uploadSlot(page, 'original', 'sig-orig.pdf', PDF_MIME, warmOrig);
      await uploadSlot(page, 'modified', 'sig-mod.pdf', PDF_MIME, warmMod);
      await page.locator('#create').click();
      await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 120_000 });

      // Warm run reuses cached OCR models (0 new /ocr-models/ requests)
      expect(ocrModelFetches).toBe(fetchesBeforeWarm);

      // Visual-only state: 0 text changes, >= 1 visual change
      await expect(page.locator('#changes-total')).toHaveText('0');
      const visualCountText = await page.locator('#summary [data-count="visual"]').textContent();
      expect(Number(visualCountText)).toBeGreaterThanOrEqual(1);
      await expect(page.locator('#ocr-visual-banner-text')).toContainText('No text wording changed');

      // Changed-pages PDF disabled on visual-only diff, Annotated Original PDF stays enabled
      await page.locator('#download-more').click();
      await expect(page.locator('#download-menu [data-format="pdf-changed"]')).toBeDisabled();
      await expect(page.locator('#download-menu [data-format="pdf-annotated"]')).toBeEnabled();
      await page.keyboard.press('Escape');

      // Pressing Next Change arrow from Flowing view jumps straight to Original Pages visual stop (single-page default -> 1 .rl-cur; side by side -> 2 .rl-cur)
      await expect(page.locator('#change-counter')).toHaveText(/^0 \/ [1-9]\d*$/);
      await page.locator('#next-change').click();
      await expect(page.locator('#view-original')).toHaveAttribute('aria-pressed', 'true');
      await expect(page.locator('#change-counter')).toHaveText(/^1 \/ [1-9]\d*$/);
      await expect(page.locator('#pdf-original-host .rl-cur')).toHaveCount(1);

      await page.locator('#orig-layout-dual').click();
      await expect(page.locator('#orig-layout-dual')).toHaveAttribute('aria-pressed', 'true');
      await expect(page.locator('#pdf-original-host .rl-cur')).toHaveCount(2);

      // Toggling Visual Diff Off removes visual overlays and resets stop count; On restores them + Jump-to-first toast when off-page
      await page.locator('#visual-diff-off').click();
      await expect(page.locator('#visual-diff-off')).toHaveAttribute('aria-pressed', 'true');
      await expect(page.locator('#pdf-original-host .rl-hl-vis')).toHaveCount(0);
      await expect(page.locator('#change-counter')).toHaveText('0 / 0');

      await page.locator('#viewer').evaluate((el) => {
        el.scrollTop = 0;
      });
      await page.locator('#visual-diff-on').click();
      await expect(page.locator('#visual-diff-on')).toHaveAttribute('aria-pressed', 'true');
      expect(await page.locator('#pdf-original-host .rl-hl-vis').count()).toBeGreaterThanOrEqual(1);
      await expect(page.locator('#change-counter')).toHaveText(/^0 \/ [1-9]\d*$/);
      await expect(page.locator('#viewer-toast')).toContainText('Non-text visual differences on');
      await page.locator('#viewer-toast .rl-toast-btn').click();
      await expect(page.locator('#change-counter')).toHaveText(/^1 \/ [1-9]\d*$/);

      expect(errors).toEqual([]);
    } finally {
      await context.close();
    }
  });

  test('Scenario 4: mid-OCR Cancel preserves uploads and switching to Word-to-Word resets UI cleanly', async ({
    browser,
  }) => {
    const context = await browser.newContext();
    const page = await context.newPage();
    const errors = watchConsoleErrors(page);

    try {
      await page.goto('/app');
      await page.evaluate(async () => {
        if (typeof caches !== 'undefined') await caches.delete('redline-ocr-models-v1');
      });

      const scanA = await buildMixedDigitalAndScannedPdf(page, {
        page1Lines: ['Section 1.0 Header Agreement Text'],
        scanHeading: 'SCANNED ATTACHMENT A',
        scanLine: 'SIGNED VERSION ALPHA',
      });
      const scanB = await buildMixedDigitalAndScannedPdf(page, {
        page1Lines: ['Section 1.0 Header Agreement Text Modified'],
        scanHeading: 'SCANNED ATTACHMENT B',
        scanLine: 'SIGNED VERSION BETA',
      });

      let holdModelFetch = true;
      let releaseModelFetch: (() => void) | undefined;
      await page.route('**/ocr-models/v1/pp-ocrv6_small_rec.onnx', async (route) => {
        if (holdModelFetch) {
          await new Promise<void>((resolve) => {
            releaseModelFetch = resolve;
            setTimeout(resolve, 15_000);
          });
        }
        await route.abort().catch(() => {});
      });

      await uploadSlot(page, 'original', 'scan-a.pdf', PDF_MIME, scanA);
      await uploadSlot(page, 'modified', 'scan-b.pdf', PDF_MIME, scanB);
      await page.locator('#create').click();

      await expect(page.locator('#create-cancel')).toBeVisible({ timeout: 30_000 });
      await page.locator('#create-cancel').click();
      holdModelFetch = false;
      releaseModelFetch?.();

      await expect(page.locator('#status')).toHaveAttribute('data-state', 'cancelled', { timeout: 20_000 });
      await expect(page.locator('#file-original')).toBeVisible();
      await expect(page.locator('#name-original')).toHaveText('scan-a');
      await expect(page.locator('#file-modified')).toBeVisible();
      await expect(page.locator('#name-modified')).toHaveText('scan-b');

      // Now compare a Word-to-Word pair and confirm Phase 1 UI resets cleanly
      const docxPair = await buildPair(PAIR_SPECS[0]!);
      await uploadSlot(page, 'original', 'orig.docx', DOCX_MIME, docxPair.original);
      await uploadSlot(page, 'modified', 'mod.docx', DOCX_MIME, docxPair.modified);
      await page.locator('#create').click();
      await expect(page.locator('#status')).toHaveAttribute('data-state', 'done', { timeout: 60_000 });

      await expect(page.locator('#card-formatting')).toBeVisible();
      await expect(page.locator('#card-visual')).toBeHidden();
      await expect(page.locator('#view-mode-switch')).toBeHidden();
      await expect(page.locator('#visual-diff-switch')).toBeHidden();
      await expect(page.locator('#ocr-visual-banner')).toBeHidden();
      await expect(page.locator('#pdf-original-host')).toBeHidden();
      await expect(page.locator('#doc')).toBeVisible();
      await expect(page.locator('.rl-foot')).toContainText(
        'Compared in your browser. Nothing is uploaded, except to make a PDF, which is deleted at once. No AI is used.',
      );

      await page.locator('#download-more').click();
      await expect(page.locator('#download-menu [data-format="tracked"]')).toBeVisible();
      await expect(page.locator('#download-menu [data-format="pdf-annotated"]')).toBeHidden();
      await expect(page.locator('#pdf-note')).toContainText(
        'Making a PDF sends the static redline to our server, where it is deleted straight after conversion.',
      );

      expect(errors).toEqual([]);
    } finally {
      await context.close();
    }
  });
});
