/** Messages exchanged between the page and the Checker's Web Worker. */
import type { OcrAudit, Phase1InputKind, VisualPairAudit } from './pdf-compare-check';
import type { CheckReport } from './report';
import type { ViewerPageSnapshot } from './viewer-check';

export interface CheckRequest {
  type: 'check-tracked-changes' | 'check-static-redline';
  id: number;
  /** Optional ID identifying a comparison whose uploads may be reused across tracked & static checks. */
  comparisonId?: number;
  original: ArrayBuffer;
  modified: ArrayBuffer;
  output: ArrayBuffer;
  /** For the static redline: what the cover page must say. Supplied by the page, not by the Producer. */
  originalName?: string;
  modifiedName?: string;
  comparedAt?: string;
}

export interface PdfCheckRequest {
  /** 'check-pdf-complete': is all of the redline's text in the PDF? */
  type: 'check-pdf-complete';
  id: number;
  staticRedline: ArrayBuffer;
  pdf: ArrayBuffer;
}

export interface ChangedPagesCheckRequest {
  type: 'check-changed-pages';
  id: number;
  staticRedline: ArrayBuffer;
  pdf: ArrayBuffer;
  changedPages: ArrayBuffer;
}

export interface PdfCompareCheckRequest {
  type: 'check-pdf-compare';
  id: number;
  original: ArrayBuffer;
  modified: ArrayBuffer;
  originalKind: Phase1InputKind;
  modifiedKind: Phase1InputKind;
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  flowingPdf: ArrayBuffer;
  staticDocx: ArrayBuffer;
  ocrAudit: OcrAudit;
  visualAudit: VisualPairAudit[];
  pagePairs?: VisualPairAudit[];
}

export interface AnnotatedPdfCheckRequest {
  type: 'check-annotated-original-pdf';
  id: number;
  targetPdf: ArrayBuffer;
  annotatedPdf: ArrayBuffer;
  expectedVisualCount?: number;
}

export interface IssuesListCheckRequest {
  type: 'check-issues-list';
  id: number;
  staticRedlineDocx: ArrayBuffer;
  originalName: string;
  modifiedName: string;
  issuesListDocx?: ArrayBuffer;
  issuesListCsv?: ArrayBuffer;
}

export interface ScrubDocxCheckRequest {
  type: 'check-scrubbed-docx';
  id: number;
  originalDocx: ArrayBuffer;
  scrubbedDocx: ArrayBuffer;
  removeHiddenText?: boolean;
}

export interface ViewerCheckRequest {
  type: 'check-viewer';
  id: number;
  staticRedline: ArrayBuffer;
  pages: ViewerPageSnapshot[];
}

export type CheckerWorkerRequest =
  | CheckRequest
  | PdfCheckRequest
  | ChangedPagesCheckRequest
  | PdfCompareCheckRequest
  | AnnotatedPdfCheckRequest
  | IssuesListCheckRequest
  | ScrubDocxCheckRequest
  | ViewerCheckRequest;

export type CheckResponse = { type: 'checked'; id: number; report: CheckReport } | { type: 'check-crashed'; id: number; message: string };
