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
  private readonly worker: Worker;
  private readonly pending = new Map<number, Pending>();
  private nextId = 1;

  constructor() {
    this.worker = new Worker(new URL('./checker.worker.ts', import.meta.url), { type: 'module', name: 'redline-checker' });
    this.worker.onmessage = (event: MessageEvent<CheckResponse>) => {
      const response = event.data;
      const waiting = this.pending.get(response.id);
      if (!waiting) return;
      this.pending.delete(response.id);
      if (response.type === 'checked') waiting.resolve(response.report);
      else waiting.reject(new Error(response.message));
    };
    this.worker.onerror = (event) => {
      const error = new Error(event.message || 'The checker stopped unexpectedly.');
      for (const waiting of this.pending.values()) waiting.reject(error);
      this.pending.clear();
    };
  }

  checkTrackedChanges(input: CheckInput): Promise<CheckReport> {
    return this.send({ type: 'check-tracked-changes', id: this.nextId++, original: copy(input.original), modified: copy(input.modified), output: copy(input.output) });
  }

  checkStaticRedline(input: StaticCheckInput): Promise<CheckReport> {
    return this.send({
      type: 'check-static-redline',
      id: this.nextId++,
      original: copy(input.original),
      modified: copy(input.modified),
      output: copy(input.output),
      originalName: input.originalName,
      modifiedName: input.modifiedName,
      comparedAt: input.comparedAt,
    });
  }

  /** The word-for-word comparison of a PDF with its redline (reads the structure LibreOffice writes). */
  checkPdf(input: PdfCheckInput): Promise<CheckReport> {
    return this.sendPdf('check-pdf', input);
  }

  /** Is all of the redline's text in the PDF? */
  checkPdfComplete(input: PdfCheckInput): Promise<CheckReport> {
    return this.sendPdf('check-pdf-complete', input);
  }

  /** Does the changed-pages PDF hold every page on which a change is marked, and only true pages of the PDF? */
  checkChangedPages(input: ChangedPagesCheckInput): Promise<CheckReport> {
    const request: ChangedPagesCheckRequest = { type: 'check-changed-pages', id: this.nextId++, staticRedline: copy(input.staticRedline), pdf: copy(input.pdf), changedPages: copy(input.changedPages) };
    return new Promise<CheckReport>((resolve, reject) => {
      this.pending.set(request.id, { resolve, reject });
      this.worker.postMessage(request, [request.staticRedline, request.pdf, request.changedPages]);
    });
  }

  private sendPdf(type: PdfCheckRequest['type'], input: PdfCheckInput): Promise<CheckReport> {
    const request: PdfCheckRequest = { type, id: this.nextId++, staticRedline: copy(input.staticRedline), pdf: copy(input.pdf) };
    return new Promise<CheckReport>((resolve, reject) => {
      this.pending.set(request.id, { resolve, reject });
      this.worker.postMessage(request, [request.staticRedline, request.pdf]);
    });
  }

  private send(request: CheckRequest): Promise<CheckReport> {
    const id = request.id;
    return new Promise<CheckReport>((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      this.worker.postMessage(request, [request.original, request.modified, request.output]);
    });
  }

  terminate(): void {
    this.worker.terminate();
  }
}
