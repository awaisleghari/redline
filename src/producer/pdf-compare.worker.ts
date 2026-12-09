/// <reference lib="webworker" />
/**
 * Dedicated Web Worker for Phase 1 PDF-to-PDF and Word-to-PDF comparison.
 * Runs the Rust WASM core (`redline-pdf-core`) and Producer DOCX-to-IR extractor
 * off the main thread; documents stay in browser memory and never leave the device.
 */
import { docxToCanonicalIr } from './docx-to-ir';
import type { CanonicalDoc, PdfAnalysis, PdfCompareOutput, PdfProducerRequest, PdfProducerResponse } from './pdf-protocol';
import init, { analyze_pdf, compare_docs } from './pdf-wasm/pdf_compare_wasm';

declare const self: DedicatedWorkerGlobalScope;

const WASM_URL = new URL(`${import.meta.env.BASE_URL}pdf-wasm/pdf_compare_wasm_bg.wasm`, self.location.origin).href;

let ready: Promise<void> | undefined;
function wasmReady(): Promise<void> {
  ready ??= init({ module_or_path: WASM_URL })
    .then(() => undefined)
    .catch((error: unknown) => {
      ready = undefined; // allow a retry on the next request
      throw error;
    });
  return ready;
}

self.addEventListener('message', async (event: MessageEvent<PdfProducerRequest>) => {
  const request = event.data;
  let response: PdfProducerResponse;
  try {
    if (request.type === 'analyze-pdf') {
      await wasmReady();
      const analysis = JSON.parse(analyze_pdf(new Uint8Array(request.pdf))) as PdfAnalysis;
      response = { type: 'pdf-analyzed', id: request.id, analysis };
    } else if (request.type === 'extract-docx-ir') {
      const doc: CanonicalDoc = await docxToCanonicalIr(new Uint8Array(request.docx));
      response = { type: 'docx-ir-extracted', id: request.id, doc };
    } else if (request.type === 'compare-ir') {
      await wasmReady();
      const output = JSON.parse(
        compare_docs(
          JSON.stringify(request.orig),
          JSON.stringify(request.modified),
          request.origOcr ? JSON.stringify(request.origOcr) : undefined,
          request.modOcr ? JSON.stringify(request.modOcr) : undefined,
        ),
      ) as PdfCompareOutput;
      response = { type: 'ir-compared', id: request.id, output };
    } else {
      return;
    }
  } catch (error) {
    // Report the failure's own message only; never file names or document contents.
    response = {
      type: 'failed',
      id: (request as { id: number }).id,
      message: error instanceof Error ? error.message : String(error),
    };
  }
  self.postMessage(response);
});
