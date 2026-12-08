/** Messages exchanged between the page and the Checker's Web Worker. */
import type { CheckReport } from './report';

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
  /** 'check-pdf': the word-for-word comparison. 'check-pdf-complete': is all of the redline's text in the PDF? */
  type: 'check-pdf' | 'check-pdf-complete';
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

export type CheckResponse = { type: 'checked'; id: number; report: CheckReport } | { type: 'check-crashed'; id: number; message: string };
