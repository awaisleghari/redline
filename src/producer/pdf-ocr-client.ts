/**
 * Lazy client wrapper for the browser PP-OCRv6 Small Web Worker.
 * Spawns no Worker and fetches zero OCR bytes until at least one rasterized page is supplied.
 */
import type { OcrPageInput } from './pdf-protocol';
import type { OcrWorkerMessage, OcrWorkerPageRequest } from './pdf-ocr.worker';

export interface OcrRasterFrame {
  page: number;
  width: number;
  height: number;
  pdfWidthPt: number;
  pdfHeightPt: number;
  rgba: Uint8ClampedArray;
}

export interface OcrDownloadProgress {
  loadedBytes: number;
  totalBytes: number;
}

export interface OcrPageProgress {
  page: number;
  completedPages: number;
  totalPages?: number;
  elapsedMs: number;
  estimatedRemainingMs?: number;
}

export interface OcrPagesCallbacks {
  totalPages?: number;
  onDownloadProgress?: (progress: OcrDownloadProgress) => void;
  onPageDone?: (progress: OcrPageProgress) => void;
}

export interface OcrPagesResult {
  pages: OcrPageInput[];
  downloadedBytes: number;
  cacheHit: boolean;
}

function makeAbortError(): DOMException {
  return new DOMException('OCR cancelled', 'AbortError');
}

export class PdfOcrClient {
  private worker: Worker | null = null;
  private nextId = 1;
  private activeAbortCleanup: (() => void) | null = null;

  private ensureWorker(): Worker {
    if (!this.worker) {
      this.worker = new Worker(new URL('./pdf-ocr.worker.ts', import.meta.url), { type: 'module' });
    }
    return this.worker;
  }

  terminate(): void {
    if (this.activeAbortCleanup) {
      const cleanup = this.activeAbortCleanup;
      this.activeAbortCleanup = null;
      cleanup();
    }
    if (this.worker) {
      this.worker.terminate();
      this.worker = null;
    }
  }

  async ocrPages(
    frames: Iterable<OcrRasterFrame> | AsyncIterable<OcrRasterFrame>,
    callbacks: OcrPagesCallbacks = {},
    signal?: AbortSignal,
  ): Promise<OcrPagesResult> {
    if (signal?.aborted) {
      this.terminate();
      throw makeAbortError();
    }

    const pages: OcrPageInput[] = [];
    let downloadedBytes = 0;
    let allCacheHits = true;
    let completedPages = 0;
    let totalProcessingMs = 0;

    for await (const frame of frames) {
      if (signal?.aborted) {
        this.terminate();
        throw makeAbortError();
      }

      const worker = this.ensureWorker();
      const id = this.nextId++;

      const response = await new Promise<{
        result: OcrPageInput;
        downloadedBytes: number;
        cacheHit: boolean;
        elapsedMs: number;
      }>((resolve, reject) => {
        const cleanup = (): void => {
          worker.removeEventListener('message', onMessage);
          worker.removeEventListener('error', onError);
          if (signal) signal.removeEventListener('abort', onAbort);
          if (this.activeAbortCleanup === abortCleanup) {
            this.activeAbortCleanup = null;
          }
        };

        const abortCleanup = (): void => {
          worker.removeEventListener('message', onMessage);
          worker.removeEventListener('error', onError);
          if (signal) signal.removeEventListener('abort', onAbort);
          reject(makeAbortError());
        };

        const onAbort = (): void => {
          this.activeAbortCleanup = null;
          if (this.worker === worker) {
            this.worker.terminate();
            this.worker = null;
          }
          abortCleanup();
        };

        const onError = (err: ErrorEvent): void => {
          cleanup();
          reject(new Error(err.message || 'OCR Web Worker failed'));
        };

        const onMessage = (event: MessageEvent<OcrWorkerMessage>): void => {
          const msg = event.data;
          if (!msg || msg.id !== id) return;
          if (msg.type === 'download-progress') {
            callbacks.onDownloadProgress?.({
              loadedBytes: msg.loadedBytes,
              totalBytes: msg.totalBytes,
            });
            return;
          }
          if (msg.type === 'ocr-page-done') {
            cleanup();
            resolve({
              result: msg.result,
              downloadedBytes: msg.downloadedBytes,
              cacheHit: msg.cacheHit,
              elapsedMs: msg.elapsedMs,
            });
            return;
          }
          if (msg.type === 'failed') {
            cleanup();
            reject(new Error(msg.message));
          }
        };

        this.activeAbortCleanup = abortCleanup;
        worker.addEventListener('message', onMessage);
        worker.addEventListener('error', onError);
        if (signal) signal.addEventListener('abort', onAbort, { once: true });

        const transferBuffer =
          frame.rgba.byteOffset === 0 && frame.rgba.byteLength === frame.rgba.buffer.byteLength && frame.rgba.buffer instanceof ArrayBuffer
            ? frame.rgba.buffer
            : new Uint8ClampedArray(frame.rgba).buffer;

        const req: OcrWorkerPageRequest = {
          type: 'ocr-page',
          id,
          page: frame.page,
          width: frame.width,
          height: frame.height,
          pdfWidthPt: frame.pdfWidthPt,
          pdfHeightPt: frame.pdfHeightPt,
          rgbaBuffer: transferBuffer,
        };
        worker.postMessage(req, [transferBuffer]);
      });

      if (signal?.aborted) {
        this.terminate();
        throw makeAbortError();
      }

      downloadedBytes += response.downloadedBytes;
      if (!response.cacheHit) allCacheHits = false;
      pages.push(response.result);
      completedPages += 1;
      totalProcessingMs += response.elapsedMs;

      const avgMs = totalProcessingMs / completedPages;
      const estimatedRemainingMs =
        typeof callbacks.totalPages === 'number' && callbacks.totalPages > completedPages
          ? Math.round(avgMs * (callbacks.totalPages - completedPages))
          : 0;

      callbacks.onPageDone?.({
        page: frame.page,
        completedPages,
        totalPages: callbacks.totalPages,
        elapsedMs: response.elapsedMs,
        estimatedRemainingMs: typeof callbacks.totalPages === 'number' ? estimatedRemainingMs : undefined,
      });
    }

    return {
      pages,
      downloadedBytes,
      cacheHit: allCacheHits,
    };
  }
}
