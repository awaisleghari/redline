/// <reference lib="webworker" />
/**
 * The Checker's own Web Worker, separate from the one that produces outputs.
 * It receives the two uploads and an output as raw bytes and returns a report.
 */
import { checkAnnotatedOriginalPdf, checkChangedPages, checkIssuesList, checkPdfCompare, checkPdfComplete, checkScrubbedDocx, checkStaticRedline, checkTrackedChanges, checkViewerPages, createUploadCache, type UploadCache } from './index';
import type { CheckRequest, CheckResponse, CheckerWorkerRequest } from './protocol';

declare const self: DedicatedWorkerGlobalScope;

let cached: { comparisonId: number; uploads: UploadCache } | undefined;

function uploadsFor(request: CheckRequest): UploadCache | undefined {
  if (request.comparisonId === undefined) return undefined;
  if (!cached || cached.comparisonId !== request.comparisonId) {
    cached = {
      comparisonId: request.comparisonId,
      uploads: createUploadCache(new Uint8Array(request.original), new Uint8Array(request.modified)),
    };
  }
  return cached.uploads;
}

self.addEventListener('message', async (event: MessageEvent<CheckerWorkerRequest>) => {
  const request = event.data;
  if (request.type === 'check-viewer') {
    let reply: CheckResponse;
    try {
      reply = {
        type: 'checked',
        id: request.id,
        report: await checkViewerPages({
          staticRedline: new Uint8Array(request.staticRedline),
          pages: request.pages,
        }),
      };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type === 'check-scrubbed-docx') {
    cached = undefined;
    let reply: CheckResponse;
    try {
      reply = {
        type: 'checked',
        id: request.id,
        report: await checkScrubbedDocx({
          originalDocx: new Uint8Array(request.originalDocx),
          scrubbedDocx: new Uint8Array(request.scrubbedDocx),
          removeHiddenText: request.removeHiddenText,
        }),
      };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type === 'check-issues-list') {
    cached = undefined;
    let reply: CheckResponse;
    try {
      reply = {
        type: 'checked',
        id: request.id,
        report: await checkIssuesList({
          staticRedlineDocx: new Uint8Array(request.staticRedlineDocx),
          originalName: request.originalName,
          modifiedName: request.modifiedName,
          issuesListDocx: request.issuesListDocx ? new Uint8Array(request.issuesListDocx) : undefined,
          issuesListCsv: request.issuesListCsv ? new Uint8Array(request.issuesListCsv) : undefined,
        }),
      };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type === 'check-pdf-compare') {
    cached = undefined;
    let reply: CheckResponse;
    try {
      reply = {
        type: 'checked',
        id: request.id,
        report: await checkPdfCompare({
          original: new Uint8Array(request.original),
          modified: new Uint8Array(request.modified),
          originalKind: request.originalKind,
          modifiedKind: request.modifiedKind,
          originalName: request.originalName,
          modifiedName: request.modifiedName,
          comparedAt: request.comparedAt,
          flowingPdf: new Uint8Array(request.flowingPdf),
          staticDocx: new Uint8Array(request.staticDocx),
          ocrAudit: request.ocrAudit,
          visualAudit: request.visualAudit,
          pagePairs: request.pagePairs,
        }),
      };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type === 'check-annotated-original-pdf') {
    cached = undefined;
    let reply: CheckResponse;
    try {
      reply = {
        type: 'checked',
        id: request.id,
        report: await checkAnnotatedOriginalPdf({
          targetPdf: new Uint8Array(request.targetPdf),
          annotatedPdf: new Uint8Array(request.annotatedPdf),
          expectedVisualCount: request.expectedVisualCount,
        }),
      };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type === 'check-changed-pages') {
    cached = undefined;
    let reply: CheckResponse;
    try {
      reply = { type: 'checked', id: request.id, report: await checkChangedPages({ staticRedline: new Uint8Array(request.staticRedline), pdf: new Uint8Array(request.pdf), changedPages: new Uint8Array(request.changedPages) }) };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type === 'check-pdf-complete') {
    cached = undefined;
    let reply: CheckResponse;
    try {
      reply = { type: 'checked', id: request.id, report: await checkPdfComplete({ staticRedline: new Uint8Array(request.staticRedline), pdf: new Uint8Array(request.pdf) }) };
    } catch (error) {
      reply = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
    }
    self.postMessage(reply);
    return;
  }
  if (request.type !== 'check-tracked-changes' && request.type !== 'check-static-redline') return;
  let response: CheckResponse;
  try {
    const files = {
      original: new Uint8Array(request.original),
      modified: new Uint8Array(request.modified),
      output: new Uint8Array(request.output),
      uploads: uploadsFor(request),
    };
    const report =
      request.type === 'check-tracked-changes'
        ? await checkTrackedChanges(files)
        : await checkStaticRedline({ ...files, originalName: request.originalName ?? '', modifiedName: request.modifiedName ?? '', comparedAt: request.comparedAt ?? '' });
    response = { type: 'checked', id: request.id, report };
  } catch (error) {
    response = { type: 'check-crashed', id: request.id, message: error instanceof Error ? error.message : String(error) };
  }
  self.postMessage(response);
});
