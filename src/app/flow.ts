/**
 * The compare flow: produce each output, have the independent Checker review
 * it, and release it only if every one of its checks passes.
 *
 * This is the one place where an output can reach the user, and it has no path
 * that does so without a passing report for that output.
 */
import type {
  AnnotatedPdfCheckInput,
  OcrAudit,
  OcrAuditEntry,
  PdfCompareCheckInput,
  Phase1InputKind,
  VisualPairAudit,
} from '../checker/pdf-compare-check';
import { CHECK_TITLES, CHECKS_FOR, type CheckReport, type OutputKind } from '../checker/report';
import type { PdfExportMeta } from '../producer/local-exporters';
import type { OcrRasterFrame } from '../producer/pdf-ocr-client';
import type {
  CanonicalDoc,
  CompareIrInput,
  OcrPageInput,
  PdfAnalysis,
  PdfCompareOutput,
  VisualDiffBox,
} from '../producer/pdf-protocol';

export interface ChangeCounts {
  insertions: number;
  deletions: number;
  moves: number;
  formattingChanges: number;
}

export interface ComparisonDetails {
  /** File names as shown to the user. */
  originalName: string;
  modifiedName: string;
  /** Date and time of the comparison, formatted for display. */
  comparedAt: string;
  /** Which uploads contained tracked changes of their own (they are compared as if accepted). */
  trackedChangesIn?: 'original' | 'modified' | 'both';
}

type Files = { original: Uint8Array; modified: Uint8Array; output: Uint8Array };

export interface FlowDependencies {
  /** The Producer: make the tracked-changes file. */
  produce: (original: Uint8Array, modified: Uint8Array) => Promise<{ trackedChanges: Uint8Array; engineMs: number }>;
  /** Optional fallback Producer (used during Pillar 3 PR 2 cutover when primary fails or is withheld). */
  fallbackProduce?: (original: Uint8Array, modified: Uint8Array) => Promise<{ trackedChanges: Uint8Array; engineMs: number }>;
  /** The Producer: make the static redline from the tracked-changes file. */
  makeStatic: (trackedChanges: Uint8Array, original: Uint8Array, details: ComparisonDetails) => Promise<{ staticRedline: Uint8Array; counts: ChangeCounts }>;
  /** The Checker: review each output against the two uploads. */
  checkTracked: (input: Files) => Promise<CheckReport>;
  checkStatic: (input: Files & ComparisonDetails) => Promise<CheckReport>;
}

export interface Reviewed {
  report: CheckReport;
  /** The output file. Present only when every check passed. */
  file?: Uint8Array;
}

export interface FlowResult {
  tracked: Reviewed;
  staticRedline: Reviewed;
  /** The Producer's change counts. Present only when the static redline was released (the Checker has then confirmed them). */
  counts?: ChangeCounts;
  engineMs: number;
  /** True when the fallback engine produced the returned result (never counted as primary success). */
  usedFallback?: boolean;
}

/** Thrown when the Producer cannot compare the documents at all; there is then nothing to check. */
export class ProducerError extends Error {}

/** A report saying an output could not be produced or checked. The output is withheld, exactly as for a failed check. */
export function checkerUnavailable(kind: OutputKind, message: string): CheckReport {
  return {
    output: kind,
    passed: false,
    checks: CHECKS_FOR[kind].map((id) => ({ id, title: CHECK_TITLES[id], passed: false, failure: { message } })),
  };
}

const reason = (error: unknown): string => (error instanceof Error ? error.message : String(error));

/** Release a file only on an explicit, complete pass of every check its kind requires. */
function review(kind: OutputKind, file: Uint8Array, report: CheckReport): Reviewed {
  const required = CHECKS_FOR[kind];
  const complete = report.output === kind && required.every((id) => report.checks.some((c) => c.id === id && c.passed === true));
  const released = report.passed === true && complete && report.checks.every((c) => c.passed === true);
  return released ? { report, file } : { report: { ...report, passed: false } };
}

export interface PdfDependencies {
  /** The one server step: send the static redline for conversion and receive the PDF. */
  convert: (staticRedline: Uint8Array) => Promise<Uint8Array>;
  /** The Checker: is all of the static redline's text in the PDF made from it? */
  check: (input: { staticRedline: Uint8Array; pdf: Uint8Array }) => Promise<CheckReport>;
}

export interface PdfResult {
  /** The PDF. Present whenever the converter returned one. */
  file?: Uint8Array;
  /** The Checker's report on the PDF (or why no PDF came back). */
  report: CheckReport;
  /** The PDF passed that check in full (the page's check: all of the redline's text is in it). */
  matched: boolean;
}

/** A PDF file begins with these characters. */
const isPdf = (bytes: Uint8Array): boolean => bytes.length >= 5 && String.fromCharCode(...bytes.subarray(0, 5)) === '%PDF-';

/**
 * Make the PDF of a static redline that the Checker has already passed.
 *
 * The PDF is a conversion of a checked file, and it is offered whenever the converter returns one (owner's
 * decision, 2026-12-01: a redline must not be refused merely for being converted to PDF). The Checker checks
 * that all of the redline's text is in the PDF (owner's decision, 2026-12-02); the result is shown beside the PDF
 * and does not hold it back. The two Word files are different: they reach the user only on a complete pass
 * (`review`, above).
 */
export async function runPdf(staticRedline: Uint8Array, deps: PdfDependencies): Promise<PdfResult> {
  let pdf: Uint8Array;
  try {
    pdf = await deps.convert(staticRedline);
  } catch (error) {
    return { report: checkerUnavailable('pdf', `The PDF could not be made. (${reason(error)})`), matched: false };
  }
  if (!isPdf(pdf)) return { report: checkerUnavailable('pdf', 'The PDF could not be made. (The converter did not return a PDF.)'), matched: false };
  let report: CheckReport;
  try {
    report = await deps.check({ staticRedline, pdf });
  } catch (error) {
    report = checkerUnavailable('pdf', `The PDF could not be compared with the redline. (${reason(error)})`);
  }
  // "Matched" only on an explicit, complete pass: a PDF report, at least one check, every check passed.
  const matched = report.output === 'pdf' && report.passed === true && report.checks.length > 0 && report.checks.every((c) => c.passed === true);
  return { file: pdf, report, matched };
}

export interface ChangedPagesDependencies {
  /** The Producer: cut the cover page and the pages on which a change is marked out of the PDF. Done in the browser. */
  cut: (pdf: Uint8Array, staticRedline: Uint8Array) => Promise<{ pdf: Uint8Array; kept: number[]; total: number }>;
  /** The Checker: is every page with a marked change in the file, and is every page of the file a true page of the PDF? */
  check: (input: { staticRedline: Uint8Array; pdf: Uint8Array; changedPages: Uint8Array }) => Promise<CheckReport>;
}

export interface ChangedPagesResult extends Reviewed {
  /**
   * Set when the Checker passed the file and it holds the cover page alone: no page of the PDF has a change marked
   * on it. There is then nothing worth downloading, and `file` is absent.
   */
  none?: true;
  /** How many pages the released file holds, and how many the full PDF has. */
  pages?: { kept: number; total: number };
}

/**
 * Make the changed-pages PDF from the PDF of the static redline: its cover page and the pages on which a change is
 * marked. Nothing is sent anywhere for this.
 *
 * Unlike the PDF itself, this file is held back unless the Checker passes it in full. Leaving a page out is the
 * whole point of the file, so a page left out wrongly would be a changed page the reader never sees: the file
 * reaches the user only when the Checker has found every page with a marked change in it (`review`, above). The
 * full PDF stays on offer either way.
 */
export async function runChangedPages(staticRedline: Uint8Array, pdf: Uint8Array, deps: ChangedPagesDependencies): Promise<ChangedPagesResult> {
  const kind = 'changed-pages-pdf';
  let made: { pdf: Uint8Array; kept: number[]; total: number };
  try {
    made = await deps.cut(pdf, staticRedline);
  } catch (error) {
    return { report: checkerUnavailable(kind, `The changed-pages PDF could not be made. (${reason(error)})`) };
  }
  if (!isPdf(made.pdf)) return { report: checkerUnavailable(kind, 'The changed-pages PDF could not be made. (What was made is not a PDF.)') };
  let report: CheckReport;
  try {
    report = await deps.check({ staticRedline, pdf, changedPages: made.pdf });
  } catch (error) {
    report = checkerUnavailable(kind, `The check could not be run, so the output was withheld. (${reason(error)})`);
  }
  const reviewed = review(kind, made.pdf, report);
  if (!reviewed.file) return reviewed;
  // (The file's first page says what it holds, and the Checker has confirmed that it says so truly.)
  if (made.kept.length <= 1) return { report: reviewed.report, none: true };
  return { ...reviewed, pages: { kept: made.kept.length, total: made.total } };
}

async function evaluateProduced(
  original: Uint8Array,
  modified: Uint8Array,
  details: ComparisonDetails,
  produced: { trackedChanges: Uint8Array; engineMs: number },
  deps: FlowDependencies,
): Promise<FlowResult> {
  const trackedPromise = (async (): Promise<Reviewed> => {
    let trackedReport: CheckReport;
    try {
      trackedReport = await deps.checkTracked({ original, modified, output: produced.trackedChanges });
    } catch (error) {
      trackedReport = checkerUnavailable('tracked-changes', `The check could not be run, so the output was withheld. (${reason(error)})`);
    }
    return review('tracked-changes', produced.trackedChanges, trackedReport);
  })();

  const staticPromise = (async (): Promise<{ staticRedline: Reviewed; counts?: ChangeCounts }> => {
    try {
      const made = await deps.makeStatic(produced.trackedChanges, original, details);
      let report: CheckReport;
      try {
        report = await deps.checkStatic({ original, modified, output: made.staticRedline, ...details });
      } catch (error) {
        report = checkerUnavailable('static-redline', `The check could not be run, so the output was withheld. (${reason(error)})`);
      }
      const staticRedline = review('static-redline', made.staticRedline, report);
      return { staticRedline, counts: staticRedline.file ? made.counts : undefined };
    } catch (error) {
      return { staticRedline: { report: checkerUnavailable('static-redline', `The static redline could not be made. (${reason(error)})`) } };
    }
  })();

  const [tracked, { staticRedline, counts }] = await Promise.all([trackedPromise, staticPromise]);
  return { tracked, staticRedline, counts, engineMs: produced.engineMs };
}

const releasedCount = (result: FlowResult): number =>
  (result.tracked.file ? 1 : 0) + (result.staticRedline.file ? 1 : 0);

export async function runComparison(original: Uint8Array, modified: Uint8Array, details: ComparisonDetails, deps: FlowDependencies): Promise<FlowResult> {
  let primary: FlowResult | undefined;
  let primaryError: unknown;
  try {
    const produced = await deps.produce(original, modified);
    primary = await evaluateProduced(original, modified, details, produced, deps);
  } catch (error) {
    primaryError = error;
  }

  if (primary && (!deps.fallbackProduce || releasedCount(primary) === 2)) {
    return deps.fallbackProduce ? { ...primary, usedFallback: false } : primary;
  }

  if (!deps.fallbackProduce) {
    throw new ProducerError(reason(primaryError));
  }

  try {
    const fallbackProduced = await deps.fallbackProduce(original, modified);
    const fallback = await evaluateProduced(original, modified, details, fallbackProduced, deps);
    if (!primary || releasedCount(fallback) > releasedCount(primary)) {
      return { ...fallback, usedFallback: true };
    }
    return { ...primary, usedFallback: false };
  } catch (fallbackError) {
    if (primary) return { ...primary, usedFallback: false };
    throw new ProducerError(reason(primaryError ?? fallbackError));
  }
}

export interface PdfFlowInput {
  original: Uint8Array;
  modified: Uint8Array;
  originalKind: Phase1InputKind;
  modifiedKind: Phase1InputKind;
  details: ComparisonDetails;
}

export interface PdfFlowDependencies {
  analyzePdf: (pdf: Uint8Array) => Promise<PdfAnalysis>;
  extractDocxIr: (docx: Uint8Array) => Promise<CanonicalDoc>;
  compareIr: (input: CompareIrInput) => Promise<PdfCompareOutput>;
  rasterizePages: (pdf: Uint8Array, pageNumbers: number[], signal?: AbortSignal) => AsyncIterable<OcrRasterFrame>;
  ocrPages: (frames: AsyncIterable<OcrRasterFrame>, signal?: AbortSignal) => Promise<{ pages: OcrPageInput[] }>;
  runVisualDiff?: (input: {
    originalPdf: Uint8Array;
    modifiedPdf: Uint8Array;
    origAnalysis: PdfAnalysis;
    modAnalysis: PdfAnalysis;
    diff: PdfCompareOutput;
    origOcrPages?: OcrPageInput[];
    modOcrPages?: OcrPageInput[];
    signal?: AbortSignal;
  }) => Promise<{ boxes: VisualDiffBox[]; auditedPairs: VisualPairAudit[] }>;
  buildStaticDocx: (diff: PdfCompareOutput, meta: PdfExportMeta) => Promise<Uint8Array>;
  buildFlowingPdf: (diff: PdfCompareOutput, meta: PdfExportMeta) => Promise<Uint8Array>;
  checkPdfCompare: (input: PdfCompareCheckInput) => Promise<CheckReport>;
  onOcrNeeded?: (info: { origPages: number[]; modPages: number[]; totalPages: number }) => void;
  signal?: AbortSignal;
}

export interface PdfFlowResult {
  report: CheckReport;
  /** Released only when every check in `pdf-compare` passes (`review()`). */
  released?: {
    diff: PdfCompareOutput;
    staticDocx: Uint8Array;
    flowingPdf: Uint8Array;
    visualBoxes: VisualDiffBox[];
    origAnalysis?: PdfAnalysis;
    modAnalysis?: PdfAnalysis;
    ocrAudit: OcrAudit;
    visualAudit: VisualPairAudit[];
    targetSide: 'original' | 'modified';
  };
}

export interface AnnotatedFlowOptions {
  targetSide?: 'original' | 'modified';
  visualChangeCount?: number;
}

export interface AnnotatedFlowDependencies {
  buildAnnotated: (
    targetPdf: Uint8Array,
    diff: PdfCompareOutput,
    visualBoxes: VisualDiffBox[],
    meta: PdfExportMeta,
  ) => Promise<Uint8Array>;
  checkAnnotated: (input: AnnotatedPdfCheckInput) => Promise<CheckReport>;
}

const isAbortError = (error: unknown): boolean =>
  error !== null && typeof error === 'object' && (error as { name?: unknown }).name === 'AbortError';

function throwIfCancelled(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw new DOMException('Comparison cancelled', 'AbortError');
  }
}

function summarizeOcrAuditSide(requestedPages: number[], ocrPages: OcrPageInput[]): OcrAuditEntry[] {
  const countsByPage = new Map<number, number>();
  for (const page of ocrPages) {
    const tokens = page.lines.reduce(
      (sum, line) => sum + line.text.trim().split(/\s+/).filter(Boolean).length,
      0,
    );
    countsByPage.set(page.page, tokens);
  }
  return requestedPages
    .filter((page) => countsByPage.has(page))
    .map((page) => ({
      page,
      tokenCount: countsByPage.get(page)!,
    }));
}

/**
 * Orchestrates Phase 1 PDF-to-PDF and Word-to-PDF comparison in browser workers,
 * records neutral app-observed OCR/visual audits, builds eager exports, and
 * releases results ONLY if every independent Checker check passes (`review`).
 */
export async function runPdfComparison(input: PdfFlowInput, deps: PdfFlowDependencies): Promise<PdfFlowResult> {
  throwIfCancelled(deps.signal);

  let origAnalysis: PdfAnalysis | undefined;
  let modAnalysis: PdfAnalysis | undefined;
  let origDoc: CanonicalDoc;
  let modDoc: CanonicalDoc;

  try {
    if (input.originalKind === 'pdf') {
      origAnalysis = await deps.analyzePdf(input.original);
      origDoc = origAnalysis.doc;
    } else {
      origDoc = await deps.extractDocxIr(input.original);
    }

    throwIfCancelled(deps.signal);

    if (input.modifiedKind === 'pdf') {
      modAnalysis = await deps.analyzePdf(input.modified);
      modDoc = modAnalysis.doc;
    } else {
      modDoc = await deps.extractDocxIr(input.modified);
    }
  } catch (error) {
    if (isAbortError(error)) throw error;
    throw new ProducerError(reason(error));
  }

  throwIfCancelled(deps.signal);

  const origNeeded = (origAnalysis?.pages_needing_ocr ?? []).map((n) => n.page);
  const modNeeded = (modAnalysis?.pages_needing_ocr ?? []).map((n) => n.page);
  const ocrAudit: OcrAudit = { original: [], modified: [] };
  let origOcrPages: OcrPageInput[] | undefined;
  let modOcrPages: OcrPageInput[] | undefined;

  if (origNeeded.length + modNeeded.length > 0) {
    deps.onOcrNeeded?.({
      origPages: origNeeded,
      modPages: modNeeded,
      totalPages: origNeeded.length + modNeeded.length,
    });

    try {
      if (origNeeded.length > 0) {
        const res = await deps.ocrPages(deps.rasterizePages(input.original, origNeeded, deps.signal), deps.signal);
        origOcrPages = res.pages;
        ocrAudit.original = summarizeOcrAuditSide(origNeeded, res.pages);
      }
      throwIfCancelled(deps.signal);
      if (modNeeded.length > 0) {
        const res = await deps.ocrPages(deps.rasterizePages(input.modified, modNeeded, deps.signal), deps.signal);
        modOcrPages = res.pages;
        ocrAudit.modified = summarizeOcrAuditSide(modNeeded, res.pages);
      }
    } catch (error) {
      if (isAbortError(error)) throw error;
      throw new ProducerError(reason(error));
    }
  }

  throwIfCancelled(deps.signal);

  let diff: PdfCompareOutput;
  try {
    diff = await deps.compareIr({
      orig: origDoc,
      modified: modDoc,
      origOcr: origOcrPages,
      modOcr: modOcrPages,
    });
  } catch (error) {
    if (isAbortError(error)) throw error;
    throw new ProducerError(reason(error));
  }

  throwIfCancelled(deps.signal);

  let visualBoxes: VisualDiffBox[] = [];
  let visualAudit: VisualPairAudit[] = [];
  if (input.originalKind === 'pdf' && input.modifiedKind === 'pdf' && deps.runVisualDiff) {
    try {
      const vis = await deps.runVisualDiff({
        originalPdf: input.original,
        modifiedPdf: input.modified,
        origAnalysis: origAnalysis!,
        modAnalysis: modAnalysis!,
        diff,
        origOcrPages,
        modOcrPages,
        signal: deps.signal,
      });
      visualBoxes = vis.boxes;
      visualAudit = vis.auditedPairs;
    } catch (error) {
      if (isAbortError(error)) throw error;
      return {
        report: checkerUnavailable('pdf-compare', `Visual difference inspection failed. (${reason(error)})`),
      };
    }
  }

  throwIfCancelled(deps.signal);

  const exportMeta: PdfExportMeta = {
    originalName: input.details.originalName,
    modifiedName: input.details.modifiedName,
    comparedAt: input.details.comparedAt,
    trackedChangesIn: input.details.trackedChangesIn,
    visualChangeCount:
      input.originalKind === 'pdf' && input.modifiedKind === 'pdf' && deps.runVisualDiff ? visualBoxes.length : undefined,
    targetSide: input.modifiedKind === 'pdf' ? 'modified' : 'original',
  };

  let staticDocx: Uint8Array;
  let flowingPdf: Uint8Array;
  try {
    [staticDocx, flowingPdf] = await Promise.all([
      deps.buildStaticDocx(diff, exportMeta),
      deps.buildFlowingPdf(diff, exportMeta),
    ]);
  } catch (error) {
    return {
      report: checkerUnavailable('pdf-compare', `The local redline exports could not be made. (${reason(error)})`),
    };
  }

  if (!isPdf(flowingPdf)) {
    return {
      report: checkerUnavailable('pdf-compare', 'The Flowing Redline PDF could not be made. (Output is not a PDF.)'),
    };
  }

  const pagePairs: VisualPairAudit[] = diff.page_map.map((pm) => ({
    origPage: pm.orig_page ?? undefined,
    modPage: pm.mod_page ?? undefined,
    kind: pm.kind,
  }));

  let report: CheckReport;
  try {
    report = await deps.checkPdfCompare({
      original: input.original,
      modified: input.modified,
      originalKind: input.originalKind,
      modifiedKind: input.modifiedKind,
      originalName: input.details.originalName,
      modifiedName: input.details.modifiedName,
      comparedAt: input.details.comparedAt,
      flowingPdf,
      staticDocx,
      ocrAudit,
      visualAudit,
      pagePairs,
    });
  } catch (error) {
    report = checkerUnavailable('pdf-compare', `The check could not be run, so the output was withheld. (${reason(error)})`);
  }

  const reviewed = review('pdf-compare', flowingPdf, report);
  if (!reviewed.file) {
    return { report: reviewed.report };
  }

  return {
    report: reviewed.report,
    released: {
      diff,
      staticDocx,
      flowingPdf: reviewed.file,
      visualBoxes,
      origAnalysis,
      modAnalysis,
      ocrAudit,
      visualAudit,
      targetSide: input.modifiedKind === 'pdf' ? 'modified' : 'original',
    },
  };
}

/**
 * Lazily builds and Checker-gates Annotated Original PDF (`pdf-cmp-boxes`) on request.
 */
export async function runAnnotatedOriginalPdf(
  targetPdf: Uint8Array,
  diff: PdfCompareOutput,
  visualBoxes: VisualDiffBox[],
  details: ComparisonDetails,
  deps: AnnotatedFlowDependencies,
  options: AnnotatedFlowOptions = {},
): Promise<Reviewed> {
  const kind: OutputKind = 'annotated-original-pdf';
  const visualCount = 'visualChangeCount' in options ? options.visualChangeCount : visualBoxes.length;
  const meta: PdfExportMeta = {
    originalName: details.originalName,
    modifiedName: details.modifiedName,
    comparedAt: details.comparedAt,
    trackedChangesIn: details.trackedChangesIn,
    visualChangeCount: visualCount,
    targetSide: options.targetSide,
  };

  let annotatedPdf: Uint8Array;
  try {
    annotatedPdf = await deps.buildAnnotated(targetPdf, diff, visualBoxes, meta);
  } catch (error) {
    return {
      report: checkerUnavailable(kind, `The annotated PDF could not be made. (${reason(error)})`),
    };
  }

  if (!isPdf(annotatedPdf)) {
    return {
      report: checkerUnavailable(kind, 'The annotated PDF could not be made. (What was made is not a PDF.)'),
    };
  }

  let report: CheckReport;
  try {
    report = await deps.checkAnnotated({
      targetPdf,
      annotatedPdf,
      expectedVisualCount: visualCount ?? 0,
    });
  } catch (error) {
    report = checkerUnavailable(kind, `The check could not be run, so the output was withheld. (${reason(error)})`);
  }

  return review(kind, annotatedPdf, report);
}
