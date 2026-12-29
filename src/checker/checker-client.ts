/** Page-side handle on the Checker's Web Worker. */
import type {
  AnnotatedPdfCheckInput,
  ChangedPagesCheckInput,
  CheckInput,
  CheckReport,
  IssuesListCheckInput,
  PdfCheckInput,
  PdfCompareCheckInput,
  ScrubDocxCheckInput,
  StaticCheckInput,
  ViewerCheckInput,
} from './index';
import type {
  AnnotatedPdfCheckRequest,
  ChangedPagesCheckRequest,
  CheckRequest,
  CheckResponse,
  CheckerWorkerRequest,
  IssuesListCheckRequest,
  PdfCheckRequest,
  PdfCompareCheckRequest,
  ScrubDocxCheckRequest,
  ViewerCheckRequest,
} from './protocol';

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

  private sendRequest(request: CheckerWorkerRequest, transfer: Transferable[]): Promise<CheckReport> {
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

  /** Independent Phase 1 verification of PDF-vs-PDF and Word-vs-PDF outputs. */
  async checkPdfCompare(input: PdfCompareCheckInput): Promise<CheckReport> {
    const request: PdfCompareCheckRequest = {
      type: 'check-pdf-compare',
      id: this.nextId++,
      original: copy(input.original),
      modified: copy(input.modified),
      originalKind: input.originalKind,
      modifiedKind: input.modifiedKind,
      originalName: input.originalName,
      modifiedName: input.modifiedName,
      comparedAt: input.comparedAt,
      flowingPdf: copy(input.flowingPdf),
      staticDocx: copy(input.staticDocx),
      ocrAudit: input.ocrAudit,
      visualAudit: input.visualAudit,
      pagePairs: input.pagePairs,
    };
    return this.sendRequest(request, [request.original, request.modified, request.flowingPdf, request.staticDocx]);
  }

  /** Independent check of Annotated Original PDF bounds, cover page, and visual markers. */
  async checkAnnotatedOriginalPdf(input: AnnotatedPdfCheckInput): Promise<CheckReport> {
    const request: AnnotatedPdfCheckRequest = {
      type: 'check-annotated-original-pdf',
      id: this.nextId++,
      targetPdf: copy(input.targetPdf),
      annotatedPdf: copy(input.annotatedPdf),
      expectedVisualCount: input.expectedVisualCount,
    };
    return this.sendRequest(request, [request.targetPdf, request.annotatedPdf]);
  }

  /** Independent check of Issues List DOCX and/or CSV exports against the verified static redline. */
  async checkIssuesList(input: IssuesListCheckInput): Promise<CheckReport> {
    const request: IssuesListCheckRequest = {
      type: 'check-issues-list',
      id: this.nextId++,
      staticRedlineDocx: copy(input.staticRedlineDocx),
      originalName: input.originalName,
      modifiedName: input.modifiedName,
      issuesListDocx: input.issuesListDocx ? copy(input.issuesListDocx) : undefined,
      issuesListCsv: input.issuesListCsv ? copy(input.issuesListCsv) : undefined,
    };
    const transfer: Transferable[] = [request.staticRedlineDocx];
    if (request.issuesListDocx) transfer.push(request.issuesListDocx);
    if (request.issuesListCsv) transfer.push(request.issuesListCsv);
    return this.sendRequest(request, transfer);
  }

  /** Independent check verifying scrubbed DOCX keeps all visible content and removes targeted metadata. */
  async checkScrubbedDocx(input: ScrubDocxCheckInput): Promise<CheckReport> {
    const request: ScrubDocxCheckRequest = {
      type: 'check-scrubbed-docx',
      id: this.nextId++,
      originalDocx: copy(input.originalDocx),
      scrubbedDocx: copy(input.scrubbedDocx),
      removeHiddenText: input.removeHiddenText,
    };
    return this.sendRequest(request, [request.originalDocx, request.scrubbedDocx]);
  }

  /** Independent check comparing the static redline DOCX against laid-out viewer pages. */
  async checkViewerPages(input: ViewerCheckInput): Promise<CheckReport> {
    const request: ViewerCheckRequest = {
      type: 'check-viewer',
      id: this.nextId++,
      staticRedline: copy(input.staticRedline),
      pages: input.pages,
    };
    return this.sendRequest(request, [request.staticRedline]);
  }

  terminate(): void {
    this.disposed = true;
    const worker = this.worker;
    this.worker = undefined;
    worker?.terminate();
    this.rejectAll(new Error('The checker client has been stopped.'));
  }
}
