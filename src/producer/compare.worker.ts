/// <reference lib="webworker" />
/**
 * The compare Web Worker. The engine (docxodus, a .NET comparer compiled to
 * WebAssembly) runs here, off the main thread, so the page stays responsive.
 * Documents are handed over in memory and never leave the browser.
 */
import { convertDocxToHtml, initialize, PaginationMode } from 'docxodus/core';
import initDocxWasm, { compare_docx, render_docx_to_html } from './docx-wasm/docx_compare_wasm.js';
import { inspectUploadBytes } from './inspect-upload';
import { makeStaticRedline } from './make-static-redline';
import { makePrintCopy } from './print-copy';
import { produceTrackedChanges } from './produce';
import type { ProducerRequest, ProducerResponse } from './protocol';

declare const self: DedicatedWorkerGlobalScope;

// Before each comparison the engine waits for two animation frames, so that a
// page can paint a "loading" state first. That only makes sense on the main
// thread: a worker has nothing to paint, and browsers may pause animation
// frames while a tab is in the background, which would stall the comparison
// until the user came back. Answer those requests on an ordinary timer instead.
self.requestAnimationFrame = (callback: FrameRequestCallback): number =>
  self.setTimeout(() => callback(performance.now()), 0);
self.cancelAnimationFrame = (handle: number): void => self.clearTimeout(handle);

// The .NET runtime files are served from <site root>/wasm/ (loaded lazily ONLY on Rust failure/refusal).
const WASM_BASE = new URL(`${import.meta.env.BASE_URL}wasm/`, self.location.origin).href;
// The native Rust Word comparison & viewer engine is served from <site root>/docx-wasm/.
const DOCX_WASM_URL = new URL(`${import.meta.env.BASE_URL}docx-wasm/docx_compare_wasm_bg.wasm`, self.location.origin).href;

let ready: Promise<void> | undefined;
function engineReady(): Promise<void> {
  ready ??= initialize(WASM_BASE).catch((error: unknown) => {
    ready = undefined; // allow a retry on the next request
    throw error;
  });
  return ready;
}

let rustReadyPromise: Promise<void> | undefined;
function rustReady(): Promise<void> {
  rustReadyPromise ??= initDocxWasm({ module_or_path: DOCX_WASM_URL }).then(() => undefined).catch((error: unknown) => {
    rustReadyPromise = undefined;
    throw error;
  });
  return rustReadyPromise;
}

// Listen with addEventListener, never `self.onmessage = …`. The .NET runtime
// looks at `self.onmessage` when it starts: if a handler is already set it
// assumes it is one of its own helper threads and waits for instructions that
// never come, so the engine would never finish loading.
self.addEventListener('message', async (event: MessageEvent<ProducerRequest>) => {
  const request = event.data;
  let response: ProducerResponse;
  let transfer: Transferable[] = [];
  let fatal = false;
  try {
    if (request.type === 'compare') {
      const engine = request.engine ?? 'rust';
      const orig = new Uint8Array(request.original);
      const mod = new Uint8Array(request.modified);
      const started = performance.now();
      let result: Uint8Array;
      if (engine === 'rust') {
        await rustReady();
        const opts = JSON.stringify({ date: new Date().toISOString().replace(/\.\d{3}Z$/, 'Z') });
        try {
          result = compare_docx(orig, mod, opts);
        } catch (error) {
          if (error instanceof WebAssembly.RuntimeError) {
            // A Rust panic traps WASM and can leave linear memory poisoned: ask the client to respawn the worker.
            rustReadyPromise = undefined;
            fatal = true;
          }
          throw error;
        }
      } else {
        await engineReady();
        result = await produceTrackedChanges(orig, mod);
      }
      const engineMs = performance.now() - started;
      // Copy into a buffer we own outright so it can be handed to the page without a second copy.
      const trackedChanges = result.slice().buffer;
      response = { type: 'compared', id: request.id, trackedChanges, engineMs };
      transfer = [trackedChanges];
    } else if (request.type === 'make-static') {
      const made = await makeStaticRedline(new Uint8Array(request.trackedChanges), new Uint8Array(request.original), {
        originalName: request.originalName,
        modifiedName: request.modifiedName,
        comparedAt: request.comparedAt,
        trackedChangesIn: request.trackedChangesIn,
      });
      const staticRedline = made.docx.slice().buffer;
      response = { type: 'static-made', id: request.id, staticRedline, counts: made.counts };
      transfer = [staticRedline];
    } else if (request.type === 'render-html') {
      const engine = request.engine ?? 'rust';
      const bytes = new Uint8Array(request.docx);
      let html: string;
      if (engine === 'rust') {
        await rustReady();
        try {
          html = render_docx_to_html(bytes);
        } catch (error) {
          if (error instanceof WebAssembly.RuntimeError) {
            rustReadyPromise = undefined;
            fatal = true;
          }
          throw error;
        }
      } else {
        await engineReady();
        // Fallback: docxodus .NET HTML converter, laid out by the same JS PaginationEngine (src/app/redline-view.ts).
        html = await convertDocxToHtml(bytes, { renderHeadersAndFooters: true, renderFootnotesAndEndnotes: true, paginationMode: PaginationMode.Paginated });
      }
      response = { type: 'rendered', id: request.id, html };
    } else if (request.type === 'changed-pages') {
      // (Loaded when first asked for: most comparisons never need it.)
      const { makeChangedPagesPdf } = await import('./changed-pages');
      const made = await makeChangedPagesPdf(new Uint8Array(request.pdf), new Uint8Array(request.staticRedline));
      const pdf = made.pdf.slice().buffer;
      response = { type: 'changed-pages-made', id: request.id, pdf, kept: made.kept, total: made.total };
      transfer = [pdf];
    } else if (request.type === 'inspect-upload') {
      const inspected = await inspectUploadBytes(new Uint8Array(request.bytes));
      response = { type: 'upload-inspected', id: request.id, ...inspected };
    } else if (request.type === 'make-print-copy') {
      const copy = await makePrintCopy(new Uint8Array(request.docx));
      const docx = copy.slice().buffer;
      response = { type: 'print-copy-made', id: request.id, docx };
      transfer = [docx];
    } else if (request.type === 'scrub-docx') {
      const { scrubDocx } = await import('./scrub-docx');
      const scrubbed = await scrubDocx(new Uint8Array(request.docx), { removeHiddenText: request.removeHiddenText });
      const docx = scrubbed.docx.slice().buffer;
      response = { type: 'docx-scrubbed', id: request.id, docx, report: scrubbed.report };
      transfer = [docx];
    } else {
      return;
    }
  } catch (error) {
    // Report the failure's own message only; never file names or document contents.
    response = { type: 'failed', id: (request as { id: number }).id, message: error instanceof Error ? error.message : String(error), ...(fatal ? { fatal: true } : {}) };
  }
  self.postMessage(response, transfer);
});

// Preload only the lightweight Rust WASM engine (~1 MiB).
// The .NET docxodus runtime (~26 MiB) loads lazily only if Rust fails or is refused.
rustReady().catch(() => undefined);
