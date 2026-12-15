/**
 * Page-side handle on the Producer's dedicated PDF compare Web Worker.
 * Lazily instantiates the worker on first PDF or Word-vs-PDF operation so
 * Word-vs-Word comparisons never spin up the PDF WASM worker.
 */
import type {
  CanonicalDoc,
  CompareIrInput,
  PdfAnalysis,
  PdfCompareOutput,
  PdfProducerRequest,
  PdfProducerResponse,
} from './pdf-protocol';

export type { CompareIrInput };

interface Pending {
  resolve: (response: PdfProducerResponse) => void;
  reject: (error: Error) => void;
}

/** A private copy of the bytes in a buffer of its own, safe to transfer to the worker. */
const copy = (bytes: Uint8Array): ArrayBuffer => bytes.slice().buffer;

export class PdfCompareClient {
  private worker: Worker | undefined;
  private readonly pending = new Map<number, Pending>();
  private readonly createWorker: () => Worker;
  private disposed = false;
  private nextId = 1;

  constructor(
    createWorker: () => Worker = () =>
      new Worker(new URL('./pdf-compare.worker.ts', import.meta.url), {
        type: 'module',
        name: 'redline-pdf-compare',
      }),
  ) {
    this.createWorker = createWorker;
  }

  private attach(worker: Worker): Worker {
    worker.onmessage = (event: MessageEvent<PdfProducerResponse>) => {
      if (this.worker !== worker) return;
      const response = event.data;
      const waiting = this.pending.get(response.id);
      if (!waiting) return;
      this.pending.delete(response.id);
      if (response.type === 'failed') waiting.reject(new Error(response.message));
      else waiting.resolve(response);
    };
    const handleCrash = (message: string): void => {
      if (this.worker !== worker) return;
      this.worker = undefined;
      worker.terminate();
      this.rejectAll(new Error(message));
    };
    worker.onerror = (event) => handleCrash(event.message || 'The PDF compare engine stopped unexpectedly.');
    worker.onmessageerror = () => handleCrash('The PDF compare engine returned an unreadable reply.');
    return worker;
  }

  private rejectAll(error: Error): void {
    for (const waiting of this.pending.values()) waiting.reject(error);
    this.pending.clear();
  }

  private send(
    build: (id: number) => PdfProducerRequest,
    transfer: (request: PdfProducerRequest) => Transferable[],
  ): Promise<PdfProducerResponse> {
    if (this.disposed) return Promise.reject(new Error('The PDF compare client has been stopped.'));
    return new Promise<PdfProducerResponse>((resolve, reject) => {
      try {
        const worker = (this.worker ??= this.attach(this.createWorker()));
        const request = build(this.nextId++);
        this.pending.set(request.id, { resolve, reject });
        try {
          worker.postMessage(request, transfer(request));
        } catch (error) {
          this.pending.delete(request.id);
          reject(error instanceof Error ? error : new Error(String(error)));
        }
      } catch (error) {
        reject(error instanceof Error ? error : new Error(String(error)));
      }
    });
  }

  async analyzePdf(bytes: Uint8Array): Promise<PdfAnalysis> {
    const response = await this.send(
      (id) => ({ type: 'analyze-pdf', id, pdf: copy(bytes) }),
      (request) => (request.type === 'analyze-pdf' ? [request.pdf] : []),
    );
    if (response.type !== 'pdf-analyzed') throw new Error('The PDF compare engine gave an unexpected reply.');
    return response.analysis;
  }

  async extractDocxIr(bytes: Uint8Array): Promise<CanonicalDoc> {
    const response = await this.send(
      (id) => ({ type: 'extract-docx-ir', id, docx: copy(bytes) }),
      (request) => (request.type === 'extract-docx-ir' ? [request.docx] : []),
    );
    if (response.type !== 'docx-ir-extracted') throw new Error('The PDF compare engine gave an unexpected reply.');
    return response.doc;
  }

  async compareIr(input: CompareIrInput): Promise<PdfCompareOutput> {
    const response = await this.send(
      (id) => ({
        type: 'compare-ir',
        id,
        orig: input.orig,
        modified: input.modified,
        origOcr: input.origOcr,
        modOcr: input.modOcr,
      }),
      () => [],
    );
    if (response.type !== 'ir-compared') throw new Error('The PDF compare engine gave an unexpected reply.');
    return response.output;
  }

  terminate(): void {
    this.disposed = true;
    const worker = this.worker;
    this.worker = undefined;
    worker?.terminate();
    this.rejectAll(new Error('The PDF compare client has been stopped.'));
  }
}
