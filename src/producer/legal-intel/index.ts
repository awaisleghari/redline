/**
 * Pillar 1 Legal Insights public entry point.
 *
 * Pure TypeScript, zero DOM dependencies, zero AI APIs, `$0` server compute.
 * Complies with Redline's Producer/Checker independence boundary.
 */
import { withOriginalNumbers } from './original-numbers';
import { annotateClauseLabels } from './context';
import { auditCrossReferences } from './cross-refs';
import { extractDefinedTermRipples } from './defined-terms';
import { extractFigureChanges } from './figures-digest';
import {
  formatFiguresDigestMarkdown,
  formatFiguresDigestPlainText,
  formatFullInsightsMarkdown,
  formatFullInsightsPlainText,
} from './format-digest';
import type { LegalInsightsCounts, LegalInsightsDoc, LegalInsightsReport } from './types';

export * from './types';
export { fromPdfCompareOutput, fromStaticRedlineDocx } from './adapters';
export { extractWordFieldRefs } from './docx-fields';
export { annotateClauseLabels } from './context';
export {
  formatFiguresDigestPlainText,
  formatFiguresDigestMarkdown,
  formatFullInsightsPlainText,
  formatFullInsightsMarkdown,
} from './format-digest';
export {
  buildIssuesList,
  type IssuesListFilter,
  type IssuesListTag,
  type IssuesListRow,
  type IssuesListOptions,
  type IssuesListSummary,
} from './issues-list';
export { buildIssuesListDocx } from './issues-list-docx';
export { buildIssuesListCsv, buildIssuesListCsvBytes, ISSUES_LIST_CSV_HEADERS } from './issues-list-csv';
export { appendInsightsAppendixToPdf } from './pdf-appendix';

/**
 * Run all three deterministic Pillar 1 analyzers (Figures & Dates,
 * Defined-Term Ripples, Cross-Reference & Schedule Audit) in one pass
 * and return structured findings, counts, and ready-to-copy digests.
 */
export function analyzeLegalInsights(doc: LegalInsightsDoc): LegalInsightsReport {
  const annotatedBlocks = annotateClauseLabels(withOriginalNumbers(doc.blocks));
  const figures = extractFigureChanges(annotatedBlocks);
  const definedTerms = extractDefinedTermRipples(annotatedBlocks);
  const references = auditCrossReferences(annotatedBlocks, doc.wordFieldRefs);
  const crossRefs = references.filter((x) => !x.unfoundBefore);
  const unfoundBefore = references.filter((x) => x.unfoundBefore);

  const definedTermUsages = definedTerms.reduce((sum, t) => sum + t.usageCount, 0);
  const crossRefErrors = crossRefs.filter((x) => x.severity === 'error').length;
  const crossRefWarnings = crossRefs.filter((x) => x.severity === 'warning').length;

  const counts: LegalInsightsCounts = {
    figures: figures.length,
    definedTerms: definedTerms.length,
    definedTermUsages,
    crossRefs: crossRefs.length,
    crossRefErrors,
    crossRefWarnings,
    total: figures.length + definedTerms.length + crossRefs.length,
  };

  const baseReport: LegalInsightsReport = {
    figures,
    definedTerms,
    crossRefs,
    unfoundBefore,
    counts,
    digest: {
      figuresPlainText: '',
      figuresMarkdown: '',
      fullPlainText: '',
      fullMarkdown: '',
    },
    meta: doc.meta,
  };

  baseReport.digest = {
    figuresPlainText: formatFiguresDigestPlainText(baseReport),
    figuresMarkdown: formatFiguresDigestMarkdown(baseReport),
    fullPlainText: formatFullInsightsPlainText(baseReport),
    fullMarkdown: formatFullInsightsMarkdown(baseReport),
  };

  return baseReport;
}
