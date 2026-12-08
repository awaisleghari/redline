/** Page-side handle on the Checker's Web Worker. */
import type { ChangedPagesCheckInput, CheckInput, CheckReport, PdfCheckInput, StaticCheckInput } from './index';
import type { ChangedPagesCheckRequest, CheckRequest, CheckResponse, PdfCheckRequest } from './protocol';

interface Pending {
  resolve: (report: CheckReport) => void;
  reject: (error: Error) => void;
}

/** A private copy of the bytes in a buffer of its own, safe to hand to a worker. */
const copy = (bytes: Uint8Array): ArrayBuffer => bytes.slice().buffer;

export class CheckerClient {
  private worker: Worker | undefined;
  private readonly pending = new Map<number, Pending>();
  private readonly createWorker: () => Worker;
  private disposed = false;
  private nextId = 1;

  constructor(
    createWorker: () => Worker = () => new Worker(new URL('./checker.worker.ts', import.meta.url), { type: 'module', name: 'redline-checker' }),
  ) {
    this.createWorker = createWorker;
    this.worker = this.attach(createWorker());
  }

  private attach(worker: Worker): Worker {
    worker.onmessage = (event: MessageEvent<CheckResponse>) => {
      if (this.worker !== worker) return;
      const response = event.data;
      const waiting = this.pending.get(response.id);
      if (!waiting) return;
      this.pending.delete(response.id);
      if (response.type === 'checked') waiting.resolve(response.report);
      else waiting.reject(new Error(response.message));
    };
    const handleCrash = (message: string): void => {
      if (this.worker !== worker) return;
      this.worker = undefined;
      worker.terminate();
      this.rejectAll(new Error(message));
    };
    worker.onerror = (event) => handleCrash(event.message || 'The checker stopped unexpectedly.');
    worker.onmessageerror = () => handleCrash('The checker returned an unreadable reply.');
    return worker;
  }

  private rejectAll(error: Error): void {
    for (const waiting of this.pending.values()) waiting.reject(error);
    this.pending.clear();
  }

  private sendRequest(request: CheckRequest | PdfCheckRequest | ChangedPagesCheckRequest, transfer: Transferable[]): Promise<CheckReport> {
    if (this.disposed) return Promise.reject(new Error('The checker client has been stopped.'));
    const worker = (this.worker ??= this.attach(this.createWorker()));
    return new Promise<CheckReport>((resolve, reject) => {
      this.pending.set(request.id, { resolve, reject });
      try {
        worker.postMessage(request, transfer);
      } catch (error) {
        this.pending.delete(request.id);
        reject(error instanceof Error ? error : new Error(String(error)));
      }
    });
  }

  async checkTrackedChanges(input: CheckInput, comparisonId?: number): Promise<CheckReport> {
    const request: CheckRequest = {
      type: 'check-tracked-changes',
      id: this.nextId++,
      comparisonId,
      original: copy(input.original),
      modified: copy(input.modified),
      output: copy(input.output),
    };
    return this.sendRequest(request, [request.original, request.modified, request.output]);
  }

  async checkStaticRedline(input: StaticCheckInput, comparisonId?: number): Promise<CheckReport> {
    const request: CheckRequest = {
      type: 'check-static-redline',
      id: this.nextId++,
      comparisonId,
      original: copy(input.original),
      modified: copy(input.modified),
      output: copy(input.output),
      originalName: input.originalName,
      modifiedName: input.modifiedName,
      comparedAt: input.comparedAt,
    };
    return this.sendRequest(request, [request.original, request.modified, request.output]);
  }

  /** The word-for-word comparison of a PDF with its redline (reads the structure LibreOffice writes). */
  async checkPdf(input: PdfCheckInput): Promise<CheckReport> {
    const request: PdfCheckRequest = { type: 'check-pdf', id: this.nextId++, staticRedline: copy(input.staticRedline), pdf: copy(input.pdf) };
    return this.sendRequest(request, [request.staticRedline, request.pdf]);
  }

  /** Is all of the redline's text in the PDF? */
  async checkPdfComplete(input: PdfCheckInput): Promise<CheckReport> {
    const request: PdfCheckRequest = { type: 'check-pdf-complete', id: this.nextId++, staticRedline: copy(input.staticRedline), pdf: copy(input.pdf) };
    return this.sendRequest(request, [request.staticRedline, request.pdf]);
  }

  /** Does the changed-pages PDF hold every page on which a change is marked, and only true pages of the PDF? */
  async checkChangedPages(input: ChangedPagesCheckInput): Promise<CheckReport> {
    const request: ChangedPagesCheckRequest = { type: 'check-changed-pages', id: this.nextId++, staticRedline: copy(input.staticRedline), pdf: copy(input.pdf), changedPages: copy(input.changedPages) };
    return this.sendRequest(request, [request.staticRedline, request.pdf, request.changedPages]);
  }

  terminate(): void {
    this.disposed = true;
    const worker = this.worker;
    this.worker = undefined;
    worker?.terminate();
    this.rejectAll(new Error('The checker client has been stopped.'));
  }
}
