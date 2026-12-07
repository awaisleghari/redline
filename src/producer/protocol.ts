/** Messages exchanged between the page and the Producer's Web Worker. */

export interface CompareRequest {
  type: 'compare';
  /** Echoed back so replies can be matched to requests. */
  id: number;
  original: ArrayBuffer;
  modified: ArrayBuffer;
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
}

export interface ChangedPagesRequest {
  type: 'changed-pages';
  id: number;
  /** The PDF of the static redline. */
  pdf: ArrayBuffer;
  /** The static redline itself (the Word file): where its page margins are tells a header's or footer's mark from the main text's. */
  staticRedline: ArrayBuffer;
}

export type ProducerRequest = CompareRequest | StaticRequest | RenderRequest | ChangedPagesRequest;

export type ProducerResponse =
  | { type: 'compared'; id: number; trackedChanges: ArrayBuffer; engineMs: number }
  | { type: 'static-made'; id: number; staticRedline: ArrayBuffer; counts: { insertions: number; deletions: number; moves: number; formattingChanges: number } }
  | { type: 'rendered'; id: number; html: string }
  | { type: 'changed-pages-made'; id: number; pdf: ArrayBuffer; kept: number[]; total: number }
  | { type: 'failed'; id: number; message: string };

/** Author name given to the engine; each kind of change is then relabelled (see label-authors.ts). */
export const REVISION_AUTHOR = 'Redline';
