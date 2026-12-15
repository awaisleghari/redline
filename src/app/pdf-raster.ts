/**
 * App-layer PDF page rasterizer using PDF.js (`pdfjs-dist`).
 * Lives strictly under `src/app/` so Producer stays PDF.js-free and Checker stays Producer-free.
 */
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import * as pdfWorker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';

// Run PDF.js's parser without spawning a separate PDF.js worker URL outside our bundle.
(globalThis as unknown as { pdfjsWorker: unknown }).pdfjsWorker = pdfWorker;
export { pdfjs };

export interface RenderedPdfPage {
  page: number;
  width: number;
  height: number;
  pdfWidthPt: number;
  pdfHeightPt: number;
  rgba: Uint8ClampedArray;
}

export interface RenderPdfPagesOptions {
  targetDpi?: number;
  maxDim?: number;
  signal?: AbortSignal;
}

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw new DOMException('PDF rasterization cancelled', 'AbortError');
  }
}

export async function* renderPdfPagesToRgba(
  pdfBytes: Uint8Array,
  pageNumbers: number[],
  opts: RenderPdfPagesOptions = {},
): AsyncGenerator<RenderedPdfPage> {
  if (pageNumbers.length === 0) return;
  throwIfAborted(opts.signal);

  const targetDpi = opts.targetDpi ?? 216; // scale 3.0x relative to 72 pt/in
  const maxDim = opts.maxDim ?? 3600;
  const baseScale = targetDpi / 72;

  const loadingTask = pdfjs.getDocument({
    data: pdfBytes.slice(),
    useWorkerFetch: false,
    verbosity: 0,
  });

  try {
    const doc = await loadingTask.promise;
    for (const pageNum of pageNumbers) {
      throwIfAborted(opts.signal);
      if (!Number.isInteger(pageNum) || pageNum < 1 || pageNum > doc.numPages) {
        throw new Error(`renderPdfPagesToRgba: invalid page number ${pageNum} (total pages: ${doc.numPages})`);
      }

      const page = await doc.getPage(pageNum);
      let canvas: HTMLCanvasElement | null = null;
      try {
        throwIfAborted(opts.signal);
        const unitViewport = page.getViewport({ scale: 1 });
        const maxSideAt1x = Math.max(unitViewport.width, unitViewport.height, 1);
        const clampedScale = Math.min(baseScale, maxDim / maxSideAt1x);
        const viewport = page.getViewport({ scale: Math.max(0.25, clampedScale) });

        const w = Math.max(1, Math.round(viewport.width));
        const h = Math.max(1, Math.round(viewport.height));

        let ctx: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null = null;
        if (typeof document !== 'undefined') {
          canvas = document.createElement('canvas');
          canvas.width = w;
          canvas.height = h;
          ctx = canvas.getContext('2d', { willReadFrequently: true });
        } else if (typeof OffscreenCanvas !== 'undefined') {
          const off = new OffscreenCanvas(w, h);
          ctx = off.getContext('2d', { willReadFrequently: true });
        }

        if (!ctx) {
          throw new Error('renderPdfPagesToRgba: could not acquire 2D canvas context');
        }

        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);

        await page.render({
          canvas: canvas as HTMLCanvasElement,
          canvasContext: ctx as CanvasRenderingContext2D,
          viewport,
        }).promise;

        throwIfAborted(opts.signal);
        const imageData = ctx.getImageData(0, 0, w, h);

        yield {
          page: pageNum,
          width: w,
          height: h,
          pdfWidthPt: unitViewport.width,
          pdfHeightPt: unitViewport.height,
          rgba: new Uint8ClampedArray(imageData.data),
        };
      } finally {
        page.cleanup();
        if (canvas) {
          canvas.width = 0;
          canvas.height = 0;
        }
      }
    }
  } finally {
    await loadingTask.destroy();
  }
}
