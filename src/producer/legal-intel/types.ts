/**
 * Pure TypeScript data contracts for Pillar 1 Legal Insights
 * (1A Figures & Dates Digest, 1B Defined-Term Ripple Checker,
 * 1C Broken Cross-Reference & Schedule Audit).
 *
 * Producer-side module: zero DOM dependencies, zero Checker imports,
 * zero external AI calls.
 */

export type IntelOp = 'equal' | 'insert' | 'delete' | 'move_from' | 'move_to';

export interface IntelSpan {
  op: IntelOp;
  text: string;
  /** Redline viewer change stop number (`[data-chg="<stopId>"]`), when changed. */
  stopId?: number;
  /** Viewer or source page number for this span, when known. */
  page?: number;
  /** True for struck old clause numbers injected by RedlineOldNumber (originalText only). */
  isOldNumber?: boolean;
}

/** `running`: a header or footer, which is on the page but in no clause. */
export type IntelBlockKind = 'heading' | 'paragraph' | 'table_row' | 'footnote' | 'running';

export interface IntelBlock {
  /** Zero-based index within `LegalInsightsDoc.blocks`. */
  index: number;
  kind: IntelBlockKind;
  /** 1-based page number (viewer page if mapped, otherwise source page or 1). */
  page: number;
  /** Ordered runs composing this block. */
  spans: IntelSpan[];
  /** Which block of the PDF comparison it was made from (`data-block` in the flowing view). */
  sourceBlock?: string;
  /** Nearest preceding heading or clause label, filled by `annotateClauseLabels`. */
  clauseLabel?: string;
}

export interface WordFieldRef {
  /** Field instruction kind (`REF`, `NOTEREF`, or `PAGEREF`). */
  kind: 'REF' | 'NOTEREF' | 'PAGEREF';
  /** Bookmark target name extracted from the field instruction. */
  targetName: string;
  /** Cached visible text of the field in Word (may contain `"Error! Reference source not found."`). */
  cachedText: string;
  /** True when the bookmark target does not exist in surviving bookmarks. */
  missingTarget: boolean;
  /** True when the cached text itself shows a Word error message. */
  hasCachedError: boolean;
  /** Plain-text snippet of the surrounding paragraph for context matching. */
  contextText: string;
  /** Where the field appeared. */
  part: 'body' | 'footnote' | 'endnote';
}

export type InsightsPairKind = 'docx-docx' | 'pdf-pdf' | 'docx-pdf' | 'pdf-docx';

export interface LegalInsightsDoc {
  blocks: IntelBlock[];
  /** Optional Word field audit entries from the modified `.docx`. */
  wordFieldRefs?: WordFieldRef[];
  meta?: {
    originalName?: string;
    modifiedName?: string;
    comparedAt?: string;
    pairKind?: InsightsPairKind;
  };
}

export interface JumpTarget {
  /** Preferred viewer jump handle matching `[data-chg="<stopId>"]`. */
  stopId?: number;
  /** Fallback block index within `LegalInsightsDoc.blocks`. */
  blockIndex: number;
  /** 1-based page number for the finding. */
  page: number;
  /** Exact short text to locate / pulse inside the target block when `stopId` is absent. */
  highlightText?: string;
}

export type FigureCategory = 'currency' | 'percentage' | 'duration' | 'date' | 'threshold';
export type FigureChangeKind = 'modified' | 'added' | 'removed';

export interface FigureChange {
  id: string;
  clauseLabel: string;
  page: number;
  category: FigureCategory;
  changeKind: FigureChangeKind;
  before: string | null;
  after: string | null;
  contextSnippet: string;
  jump: JumpTarget;
}

export type DefinedTermStatus = 'modified' | 'added' | 'deleted';

export interface DefinedTermUsage {
  clauseLabel: string;
  page: number;
  snippet: string;
  occurrenceCount: number;
  jump: JumpTarget;
}

export interface DefinedTermRipple {
  id: string;
  term: string;
  status: DefinedTermStatus;
  definitionClauseLabel: string;
  definitionPage: number;
  beforeSnippet: string;
  afterSnippet: string;
  diffSpans: IntelSpan[];
  usageCount: number;
  usages: DefinedTermUsage[];
  definitionJump: JumpTarget;
}

export type CrossRefSeverity = 'error' | 'warning';
export type CrossRefReasonKind = 'broken' | 'shifted' | 'word_field_error';

export interface CrossRefIssue {
  id: string;
  referenceText: string;
  targetKey: string;
  severity: CrossRefSeverity;
  reasonKind: CrossRefReasonKind;
  /** For a Word field: Word itself prints an error in the place of the reference. */
  printsError?: boolean;
  reason: string;
  clauseLabel: string;
  page: number;
  contextSnippet: string;
  jump: JumpTarget;
}

export interface LegalInsightsCounts {
  figures: number;
  definedTerms: number;
  definedTermUsages: number;
  crossRefs: number;
  crossRefErrors: number;
  crossRefWarnings: number;
  total: number;
}

export interface LegalInsightsDigest {
  figuresPlainText: string;
  figuresMarkdown: string;
  fullPlainText: string;
  fullMarkdown: string;
}

export interface LegalInsightsReport {
  figures: FigureChange[];
  definedTerms: DefinedTermRipple[];
  crossRefs: CrossRefIssue[];
  counts: LegalInsightsCounts;
  digest: LegalInsightsDigest;
  meta?: LegalInsightsDoc['meta'];
}
