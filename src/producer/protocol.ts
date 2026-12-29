/** Messages exchanged between the page and the Producer's Web Worker. */
import type { ScrubDocxReport } from './scrub-docx';

export type CompareEngine = 'rust' | 'docxodus';

export interface CompareRequest {
  type: 'compare';
  /** Echoed back so replies can be matched to requests. */
  id: number;
  original: ArrayBuffer;
  modified: ArrayBuffer;
  /** Engine to run for this comparison (defaults to 'rust' during Pillar 3 PR 2 cutover). */
  engine?: CompareEngine;
}

export interface StaticRequest {
  type: 'make-static';
  id: number;
  trackedChanges: ArrayBuffer;
  original: ArrayBuffer;
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  trackedChangesIn?: 'original' | 'modified' | 'both';
}

export interface RenderRequest {
  type: 'render-html';
  id: number;
  docx: ArrayBuffer;
  /** Renderer engine to run (defaults to 'rust'; 'docxodus' loads .NET WASM on demand as fallback). */
  engine?: CompareEngine;
}

export interface ChangedPagesRequest {
  type: 'changed-pages';
  id: number;
  /** The PDF of the static redline. */
  pdf: ArrayBuffer;
  /** The static redline itself (the Word file): where its page margins are tells a header's or footer's mark from the main text's. */
  staticRedline: ArrayBuffer;
}

export interface InspectUploadRequest {
  type: 'inspect-upload';
  id: number;
  bytes: ArrayBuffer;
}

export interface PrintCopyRequest {
  type: 'make-print-copy';
  id: number;
  docx: ArrayBuffer;
}

export interface ScrubDocxRequest {
  type: 'scrub-docx';
  id: number;
  docx: ArrayBuffer;
  removeHiddenText?: boolean;
}

export type ProducerRequest =
  | CompareRequest
  | StaticRequest
  | RenderRequest
  | ChangedPagesRequest
  | InspectUploadRequest
  | PrintCopyRequest
  | ScrubDocxRequest;

export type ProducerResponse =
  | { type: 'compared'; id: number; trackedChanges: ArrayBuffer; engineMs: number }
  | { type: 'static-made'; id: number; staticRedline: ArrayBuffer; counts: { insertions: number; deletions: number; moves: number; formattingChanges: number } }
  | { type: 'rendered'; id: number; html: string }
  | { type: 'changed-pages-made'; id: number; pdf: ArrayBuffer; kept: number[]; total: number }
  | { type: 'upload-inspected'; id: number; valid: boolean; hasTrackedChanges: boolean; mainTextBytes: number }
  | { type: 'print-copy-made'; id: number; docx: ArrayBuffer }
  | { type: 'docx-scrubbed'; id: number; docx: ArrayBuffer; report: ScrubDocxReport }
  | { type: 'failed'; id: number; message: string; fatal?: boolean };

/** Author name given to the engine; each kind of change is then relabelled (see label-authors.ts). */
export const REVISION_AUTHOR = 'Redline';
