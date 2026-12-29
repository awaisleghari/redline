/**
 * Page-side handle on the Producer's Web Worker: make the tracked-changes file
 * from two uploads, and the static redline from the tracked-changes file.
 */
import type { UploadInspection } from './inspect-upload';
import type { CompareEngine, ProducerRequest, ProducerResponse } from './protocol';
import type { ScrubDocxOptions, ScrubDocxReport, ScrubDocxResult } from './scrub-docx';

export type { CompareEngine, ScrubDocxOptions, ScrubDocxReport, ScrubDocxResult, UploadInspection };

export interface CompareResult {
  /** The tracked-changes Word file. */
  trackedChanges: Uint8Array;
  /** Time the engine itself spent comparing, in milliseconds. */
  engineMs: number;
}

export interface StaticResult {
  staticRedline: Uint8Array;
  counts: { insertions: number; deletions: number; moves: number; formattingChanges: number };
}

export interface ChangedPagesResult {
  pdf: Uint8Array;
  /** The pages of the full PDF it holds, from 1, in order. The first is the cover page. */
  kept: number[];
  total: number;
}

export interface StaticDetails {
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  trackedChangesIn?: 'original' | 'modified' | 'both';
}

interface Pending {
  resolve: (response: ProducerResponse) => void;
  reject: (error: Error) => void;
}

/** A private copy of the bytes in a buffer of its own, safe to hand to the worker. */
const copy = (bytes: Uint8Array): ArrayBuffer => bytes.slice().buffer;

export class CompareClient {
  private worker: Worker | undefined;
  private readonly pending = new Map<number, Pending>();
  private readonly createWorker: () => Worker;
  private disposed = false;
  private nextId = 1;

  constructor(
    createWorker: () => Worker = () => new Worker(new URL('./compare.worker.ts', import.meta.url), { type: 'module', name: 'redline-compare' }),
  ) {
    this.createWorker = createWorker;
    this.worker = this.attach(createWorker());
  }

  private attach(worker: Worker): Worker {
    const handleCrash = (message: string): void => {
      if (this.worker !== worker) return;
      this.worker = undefined;
      worker.terminate();
      this.rejectAll(new Error(message));
    };
    worker.onmessage = (event: MessageEvent<ProducerResponse>) => {
      if (this.worker !== worker) return;
      const response = event.data;
      if (response.type === 'failed' && response.fatal) {
        // Poisoned WASM instance: terminate worker so the next call respawns a clean one.
        handleCrash(response.message);
        return;
      }
      const waiting = this.pending.get(response.id);
      if (!waiting) return;
      this.pending.delete(response.id);
      if (response.type === 'failed') waiting.reject(new Error(response.message));
      else waiting.resolve(response);
    };
    worker.onerror = (event) => handleCrash(event.message || 'The compare engine stopped unexpectedly.');
    worker.onmessageerror = () => handleCrash('The compare engine returned an unreadable reply.');
    return worker;
  }

  private rejectAll(error: Error): void {
    for (const waiting of this.pending.values()) waiting.reject(error);
    this.pending.clear();
  }

  private send(build: (id: number) => ProducerRequest, transfer: (request: ProducerRequest) => Transferable[]): Promise<ProducerResponse> {
    if (this.disposed) return Promise.reject(new Error('The compare client has been stopped.'));
    const worker = (this.worker ??= this.attach(this.createWorker()));
    const request = build(this.nextId++);
    return new Promise<ProducerResponse>((resolve, reject) => {
      this.pending.set(request.id, { resolve, reject });
      try {
        worker.postMessage(request, transfer(request));
      } catch (error) {
        this.pending.delete(request.id);
        reject(error instanceof Error ? error : new Error(String(error)));
      }
    });
  }

  /** Validate an uploaded file, check for tracked changes, and measure main text bytes off the main thread. */
  async inspectUpload(bytes: Uint8Array): Promise<UploadInspection> {
    const response = await this.send(
      (id) => ({ type: 'inspect-upload', id, bytes: copy(bytes) }),
      (request) => (request.type === 'inspect-upload' ? [request.bytes] : []),
    );
    if (response.type !== 'upload-inspected') throw new Error('The compare engine gave an unexpected reply.');
    return { valid: response.valid, hasTrackedChanges: response.hasTrackedChanges, mainTextBytes: response.mainTextBytes };
  }

  /** The worker receives its own copies; the caller's bytes stay usable (the Checker needs them). */
  async compare(original: Uint8Array, modified: Uint8Array, engine: CompareEngine = 'rust'): Promise<CompareResult> {
    const response = await this.send(
      (id) => ({ type: 'compare', id, original: copy(original), modified: copy(modified), engine }),
      (request) => (request.type === 'compare' ? [request.original, request.modified] : []),
    );
    if (response.type !== 'compared') throw new Error('The compare engine gave an unexpected reply.');
    return { trackedChanges: new Uint8Array(response.trackedChanges), engineMs: response.engineMs };
  }

  async makeStatic(trackedChanges: Uint8Array, original: Uint8Array, details: StaticDetails): Promise<StaticResult> {
    const response = await this.send(
      (id) => ({ type: 'make-static', id, trackedChanges: copy(trackedChanges), original: copy(original), ...details }),
      (request) => (request.type === 'make-static' ? [request.trackedChanges, request.original] : []),
    );
    if (response.type !== 'static-made') throw new Error('The compare engine gave an unexpected reply.');
    return { staticRedline: new Uint8Array(response.staticRedline), counts: response.counts };
  }

  /** Produce the print copy sent to the PDF converter off the main thread. */
  async makePrintCopy(docx: Uint8Array): Promise<Uint8Array> {
    const response = await this.send(
      (id) => ({ type: 'make-print-copy', id, docx: copy(docx) }),
      (request) => (request.type === 'make-print-copy' ? [request.docx] : []),
    );
    if (response.type !== 'print-copy-made') throw new Error('The compare engine gave an unexpected reply.');
    return new Uint8Array(response.docx);
  }

  /** The document as a web page, for the in-page viewer (defaults to native Rust; 'docxodus' is lazy fallback). */
  async renderHtml(docx: Uint8Array, engine: CompareEngine = 'rust'): Promise<string> {
    const response = await this.send(
      (id) => ({ type: 'render-html', id, docx: copy(docx), engine }),
      (request) => (request.type === 'render-html' ? [request.docx] : []),
    );
    if (response.type !== 'rendered') throw new Error('The viewer gave an unexpected reply.');
    return response.html;
  }

  /** The changed-pages PDF: the cover page of the PDF and the pages on which a change is marked. Cut here, in the browser. */
  async changedPages(pdf: Uint8Array, staticRedline: Uint8Array): Promise<ChangedPagesResult> {
    const response = await this.send(
      (id) => ({ type: 'changed-pages', id, pdf: copy(pdf), staticRedline: copy(staticRedline) }),
      (request) => (request.type === 'changed-pages' ? [request.pdf, request.staticRedline] : []),
    );
    if (response.type !== 'changed-pages-made') throw new Error('The compare engine gave an unexpected reply.');
    return { pdf: new Uint8Array(response.pdf), kept: response.kept, total: response.total };
  }

  /** Scrub metadata, tracked changes, comments, RSIDs, and optionally hidden text in the worker. */
  async scrubDocx(docx: Uint8Array, options: ScrubDocxOptions = {}): Promise<ScrubDocxResult> {
    const response = await this.send(
      (id) => ({ type: 'scrub-docx', id, docx: copy(docx), removeHiddenText: options.removeHiddenText }),
      (request) => (request.type === 'scrub-docx' ? [request.docx] : []),
    );
    if (response.type !== 'docx-scrubbed') throw new Error('The compare engine gave an unexpected reply.');
    return { docx: new Uint8Array(response.docx), report: response.report };
  }

  terminate(): void {
    this.disposed = true;
    const worker = this.worker;
    this.worker = undefined;
    worker?.terminate();
    this.rejectAll(new Error('The compare client has been stopped.'));
  }
}
