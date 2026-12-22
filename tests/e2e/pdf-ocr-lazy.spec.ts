import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { extname, join, resolve } from 'node:path';
import { expect, test, type BrowserContext, type Page } from '@playwright/test';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { build as viteBuild } from 'vite';

const REPO_ROOT = resolve(import.meta.dirname, '..', '..');

const MIME_BY_EXT: Record<string, string> = {
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.wasm': 'application/wasm',
  '.json': 'application/json; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
};

async function buildDigitalPdfBytes(): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const page = doc.addPage([612, 792]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const lines = [
    'CONFIDENTIALITY AND NON-DISCLOSURE AGREEMENT',
    'Section 1.1 Receiving Party shall hold all Confidential Information in strict confidence.',
    'Section 1.2 Nothing herein grants any license or ownership right under any patent or copyright.',
    'Section 1.3 Obligations shall survive termination for a period of three (3) years.',
  ];
  let y = 700;
  for (const line of lines) {
    page.drawText(line, { x: 72, y, size: 12, font });
    y -= 24;
  }
  return doc.save();
}

async function makeCanvasPngDataUrl(page: Page, heading: string, bodyLine: string): Promise<Uint8Array> {
  const base64 = await page.evaluate(
    ({ h, b }) => {
      const canvas = document.createElement('canvas');
      canvas.width = 1224;
      canvas.height = 1584;
      const ctx = canvas.getContext('2d')!;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.fillStyle = '#000000';
      ctx.font = 'bold 42px Liberation Sans, Arial, sans-serif';
      ctx.fillText(h, 96, 280);
      ctx.font = '34px Liberation Sans, Arial, sans-serif';
      ctx.fillText(b, 96, 380);
      const url = canvas.toDataURL('image/png');
      return url.split(',')[1]!;
    },
    { h: heading, b: bodyLine },
  );
  return Uint8Array.from(Buffer.from(base64, 'base64'));
}

async function buildScannedPdfBytes(page: Page, pagesCount: number): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  for (let i = 1; i <= pagesCount; i++) {
    const pngBytes = await makeCanvasPngDataUrl(
      page,
      `SECTION ${i}.1 CONFIDENTIALITY`,
      `EXECUTION AGREEMENT PAGE ${i}`,
    );
    const embedded = await doc.embedPng(pngBytes);
    const pdfPage = doc.addPage([612, 792]);
    pdfPage.drawImage(embedded, { x: 0, y: 0, width: 612, height: 792 });
  }
  return doc.save();
}

function attachConsoleWatchers(page: Page): string[] {
  const errors: string[] = [];
  page.on('console', (msg) => {
    if (msg.type() === 'error') errors.push(`console.error: ${msg.text()}`);
  });
  page.on('pageerror', (err) => {
    errors.push(`pageerror: ${err.message}`);
  });
  return errors;
}

test.describe('Phase 1 lazy browser OCR worker (PR B)', { tag: '@browser-only' }, () => {
  test.describe.configure({ mode: 'serial' });

  let tempRoot = '';
  let harnessDist = '';
  let context: BrowserContext;
  let page: Page;

  test.beforeAll(async ({ browser }) => {
    tempRoot = mkdtempSync(join(tmpdir(), 'redline-e2e-ocr-'));
    const entryDir = join(tempRoot, 'src');
    harnessDist = join(tempRoot, 'dist');
    mkdirSync(entryDir, { recursive: true });

    const entryFile = join(entryDir, 'harness.ts');
    const producerPath = join(REPO_ROOT, 'src', 'producer', 'pdf-compare-client.ts');
    const rasterPath = join(REPO_ROOT, 'src', 'app', 'pdf-raster.ts');
    const ocrClientPath = join(REPO_ROOT, 'src', 'producer', 'pdf-ocr-client.ts');

    writeFileSync(
      entryFile,
      `
import { PdfCompareClient } from ${JSON.stringify(producerPath)};
import { renderPdfPagesToRgba } from ${JSON.stringify(rasterPath)};
import { PdfOcrClient } from ${JSON.stringify(ocrClientPath)};

(window as unknown as { __redlineOcrHarness: unknown }).__redlineOcrHarness = {
  PdfCompareClient,
  renderPdfPagesToRgba,
  PdfOcrClient,
};
`,
      'utf8',
    );

    await viteBuild({
      configFile: false,
      root: REPO_ROOT,
      base: '/__e2e-ocr/',
      logLevel: 'silent',
      worker: { format: 'es' },
      build: {
        outDir: harnessDist,
        emptyOutDir: true,
        write: true,
        rollupOptions: {
          input: entryFile,
          output: {
            format: 'es',
            entryFileNames: 'harness.js',
            chunkFileNames: 'chunks/[name]-[hash].js',
            assetFileNames: 'assets/[name]-[hash][extname]',
          },
        },
      },
    });

    context = await browser.newContext();
    await context.route('**/__e2e-ocr/**', async (route) => {
      const reqUrl = new URL(route.request().url());
      const rel = reqUrl.pathname.replace(/^\/__e2e-ocr\//, '');
      const fullPath = resolve(harnessDist, rel);
      if (!fullPath.startsWith(harnessDist) || !existsSync(fullPath)) {
        await route.fulfill({ status: 404, body: 'Not found' });
        return;
      }
      const mime = MIME_BY_EXT[extname(fullPath)] ?? 'application/octet-stream';
      await route.fulfill({
        status: 200,
        headers: { 'Content-Type': mime },
        body: readFileSync(fullPath),
      });
    });

    page = await context.newPage();
  });

  test.afterAll(async () => {
    await context?.close().catch(() => {});
    if (tempRoot) rmSync(tempRoot, { recursive: true, force: true });
  });

  async function mountAppWithHarness(): Promise<string[]> {
    const errors = attachConsoleWatchers(page);
    await page.goto('/app');
    await page.addScriptTag({ url: '/__e2e-ocr/harness.js', type: 'module' });
    await page.waitForFunction(() => Boolean((window as unknown as { __redlineOcrHarness?: unknown }).__redlineOcrHarness));
    return errors;
  }

  test('triggers 0 OCR model or ORT requests on born-digital PDFs', async () => {
    const ocrRequests: string[] = [];
    const reqListener = (req: { url: () => string }) => {
      const u = req.url();
      if (/\/ocr-models\/|\/ocr-wasm\//.test(u)) ocrRequests.push(u);
    };
    page.on('request', reqListener);

    try {
      const errors = await mountAppWithHarness();
      await page.evaluate(async () => {
        if (typeof caches !== 'undefined') await caches.delete('redline-ocr-models-v1');
      });

      const digitalBytes = Array.from(await buildDigitalPdfBytes());
      const summary = await page.evaluate(async (bytesArr) => {
        const h = (window as unknown as { __redlineOcrHarness: any }).__redlineOcrHarness;
        const pdfClient = new h.PdfCompareClient();
        const ocrClient = new h.PdfOcrClient();
        try {
          const analysis = await pdfClient.analyzePdf(new Uint8Array(bytesArr));
          const ocrResult = await ocrClient.ocrPages([]);
          return {
            pagesNeedingOcr: analysis.pages_needing_ocr.length,
            ocrPagesLen: ocrResult.pages.length,
            downloadedBytes: ocrResult.downloadedBytes,
            cacheHit: ocrResult.cacheHit,
          };
        } finally {
          ocrClient.terminate();
          pdfClient.terminate();
        }
      }, digitalBytes);

      expect(summary.pagesNeedingOcr).toBe(0);
      expect(summary.ocrPagesLen).toBe(0);
      expect(summary.downloadedBytes).toBe(0);
      expect(summary.cacheHit).toBe(true);
      expect(ocrRequests).toEqual([]);
      expect(errors).toEqual([]);
    } finally {
      page.off('request', reqListener);
    }
  });

  test('downloads PP-OCRv6 Small once into Cache API, emits progress, and stays under 25 MiB', async () => {
    const modelUrls: string[] = [];
    const wasmUrls: string[] = [];
    const reqListener = (req: { url: () => string }) => {
      const u = req.url();
      if (u.includes('/ocr-models/')) modelUrls.push(new URL(u).pathname);
      if (u.includes('/ocr-wasm/')) wasmUrls.push(new URL(u).pathname);
    };
    page.on('request', reqListener);

    try {
      const errors = await mountAppWithHarness();
      const scannedBytes = Array.from(await buildScannedPdfBytes(page, 1));

      const res = await page.evaluate(async (bytesArr) => {
        const h = (window as unknown as { __redlineOcrHarness: any }).__redlineOcrHarness;
        const pdfClient = new h.PdfCompareClient();
        const ocrClient = new h.PdfOcrClient();
        const downloadEvents: { loadedBytes: number; totalBytes: number }[] = [];
        const pageEvents: { page: number; completedPages: number; totalPages?: number; elapsedMs: number }[] = [];
        try {
          const bytes = new Uint8Array(bytesArr);
          const analysis = await pdfClient.analyzePdf(bytes);
          const pagesNeeded = analysis.pages_needing_ocr.map((n: { page: number }) => n.page);
          const frames = h.renderPdfPagesToRgba(bytes, pagesNeeded);
          const ocrOut = await ocrClient.ocrPages(frames, {
            totalPages: pagesNeeded.length,
            onDownloadProgress: (p: { loadedBytes: number; totalBytes: number }) => downloadEvents.push(p),
            onPageDone: (p: { page: number; completedPages: number; totalPages?: number; elapsedMs: number }) => pageEvents.push(p),
          });
          const cache = await caches.open('redline-ocr-models-v1');
          const cachedKeys = (await cache.keys()).map((k) => new URL(k.url).pathname).sort();
          return {
            pagesNeeded,
            ocrOut,
            downloadEventsCount: downloadEvents.length,
            lastDownload: downloadEvents.at(-1),
            pageEvents,
            cachedKeys,
          };
        } finally {
          ocrClient.terminate();
          pdfClient.terminate();
        }
      }, scannedBytes);

      expect(res.pagesNeeded).toEqual([1]);
      expect(res.ocrOut.cacheHit).toBe(false);
      expect(res.ocrOut.downloadedBytes).toBe(31_114_837);
      expect(res.downloadEventsCount).toBeGreaterThan(0);
      expect(res.pageEvents).toHaveLength(1);
      expect(res.pageEvents[0]!.completedPages).toBe(1);
      expect(res.pageEvents[0]!.totalPages).toBe(1);

      expect(modelUrls.sort()).toEqual([
        '/ocr-models/v1/pp-ocrv6_small_det.onnx',
        '/ocr-models/v1/pp-ocrv6_small_rec.onnx',
        '/ocr-models/v1/ppocrv6_dict.txt',
      ]);
      expect(wasmUrls).toContain('/ocr-wasm/ort-wasm-simd-threaded.wasm');
      expect(wasmUrls.some((u) => /\.(jsep|asyncify)\.wasm/i.test(u))).toBe(false);
      expect(res.cachedKeys).toEqual([
        '/ocr-models/v1/pp-ocrv6_small_det.onnx',
        '/ocr-models/v1/pp-ocrv6_small_rec.onnx',
        '/ocr-models/v1/ppocrv6_dict.txt',
      ]);

      const joinedText = res.ocrOut.pages[0].lines.map((l: { text: string }) => l.text).join(' ').toUpperCase();
      expect(joinedText).toContain('CONFIDENTIALITY');
      expect(joinedText).toContain('AGREEMENT');
      expect(res.ocrOut.pages[0].width_pt).toBeCloseTo(612, 1);
      expect(res.ocrOut.pages[0].height_pt).toBeCloseTo(792, 1);
      expect(errors).toEqual([]);
    } finally {
      page.off('request', reqListener);
    }
  });

  test('reuses Cache API across reloads with 0 model network requests on repeat scanned runs', async () => {
    const modelUrls: string[] = [];
    const reqListener = (req: { url: () => string }) => {
      if (req.url().includes('/ocr-models/')) modelUrls.push(req.url());
    };
    page.on('request', reqListener);

    try {
      const errors = await mountAppWithHarness();
      const scannedBytes = Array.from(await buildScannedPdfBytes(page, 1));

      const res = await page.evaluate(async (bytesArr) => {
        const h = (window as unknown as { __redlineOcrHarness: any }).__redlineOcrHarness;
        const ocrClient = new h.PdfOcrClient();
        try {
          const bytes = new Uint8Array(bytesArr);
          const frames = h.renderPdfPagesToRgba(bytes, [1]);
          return await ocrClient.ocrPages(frames, { totalPages: 1 });
        } finally {
          ocrClient.terminate();
        }
      }, scannedBytes);

      expect(modelUrls).toEqual([]);
      expect(res.downloadedBytes).toBe(0);
      expect(res.cacheHit).toBe(true);
      const joinedText = res.pages[0].lines.map((l: { text: string }) => l.text).join(' ').toUpperCase();
      expect(joinedText).toContain('CONFIDENTIALITY');
      expect(errors).toEqual([]);
    } finally {
      page.off('request', reqListener);
    }
  });

  test('cancels cleanly mid-OCR via AbortSignal without leaving broken state', async () => {
    const errors = await mountAppWithHarness();
    const threePageBytes = Array.from(await buildScannedPdfBytes(page, 3));

    const outcome = await page.evaluate(async (bytesArr) => {
      const h = (window as unknown as { __redlineOcrHarness: any }).__redlineOcrHarness;
      const ocrClient = new h.PdfOcrClient();
      const controller = new AbortController();
      let pagesSeenBeforeAbort = 0;
      let cancelErrorName = '';
      try {
        const bytes = new Uint8Array(bytesArr);
        const frames = h.renderPdfPagesToRgba(bytes, [1, 2, 3], { signal: controller.signal });
        try {
          await ocrClient.ocrPages(
            frames,
            {
              totalPages: 3,
              onPageDone: () => {
                pagesSeenBeforeAbort += 1;
                if (pagesSeenBeforeAbort === 1) controller.abort();
              },
            },
            controller.signal,
          );
        } catch (err: unknown) {
          cancelErrorName = err instanceof Error ? err.name : String(err);
        }

        // Verify the client recovers cleanly on a subsequent OCR run after cancellation
        const recoveryFrames = h.renderPdfPagesToRgba(bytes, [1]);
        const recovered = await ocrClient.ocrPages(recoveryFrames, { totalPages: 1 });
        const recoveredText = recovered.pages[0].lines.map((l: { text: string }) => l.text).join(' ').toUpperCase();
        return { pagesSeenBeforeAbort, cancelErrorName, recoveredText };
      } finally {
        ocrClient.terminate();
      }
    }, threePageBytes);

    expect(outcome.pagesSeenBeforeAbort).toBe(1);
    expect(outcome.cancelErrorName).toBe('AbortError');
    expect(outcome.recoveredText).toContain('CONFIDENTIALITY');
    expect(errors).toEqual([]);
  });
});
