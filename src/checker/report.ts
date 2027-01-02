/** What the Checker reports. Plain data, safe to pass between workers and to show to the user. */

export type CheckId =
  | 'accept-all'
  | 'reject-all'
  | 'static-new'
  | 'static-old'
  | 'no-tracked-changes'
  | 'cover-page'
  | 'formatting'
  | 'format-marks'
  | 'numbering'
  | 'completeness'
  | 'structure'
  | 'pdf-complete'
  | 'changed-pages-kept'
  | 'changed-pages-true'
  | 'pdf-cmp-orig-coverage'
  | 'pdf-cmp-mod-coverage'
  | 'pdf-cmp-ocr-coverage'
  | 'pdf-cmp-consistency'
  | 'pdf-cmp-boxes'
  | 'issues-list-structure'
  | 'issues-list-fidelity'
  | 'scrub-content-intact'
  | 'scrub-metadata-clean'
  | 'scrub-structure'
  | 'viewer-complete';

export type OutputKind =
  | 'tracked-changes'
  | 'static-redline'
  | 'pdf'
  | 'changed-pages-pdf'
  | 'pdf-compare'
  | 'annotated-original-pdf'
  | 'issues-list'
  | 'scrubbed-docx'
  | 'viewer';

export const PDF_COMPARE_TIER = 'Verified Character Coverage (Layout Reconstructed)';

export const PDF_COMPARE_CHECKS: readonly CheckId[] = [
  'pdf-cmp-orig-coverage',
  'pdf-cmp-mod-coverage',
  'pdf-cmp-ocr-coverage',
  'pdf-cmp-consistency',
];

/** The checks run on each kind of output, in the order they are reported. */
export const CHECKS_FOR: Record<OutputKind, CheckId[]> = {
  'tracked-changes': ['accept-all', 'reject-all', 'formatting', 'numbering', 'completeness', 'structure'],
  'static-redline': ['static-new', 'static-old', 'no-tracked-changes', 'cover-page', 'formatting', 'format-marks', 'numbering', 'completeness', 'structure'],
  pdf: ['pdf-complete'],
  'changed-pages-pdf': ['changed-pages-kept', 'changed-pages-true'],
  'pdf-compare': [...PDF_COMPARE_CHECKS],
  'annotated-original-pdf': ['pdf-cmp-boxes'],
  'issues-list': ['issues-list-structure', 'issues-list-fidelity'],
  'scrubbed-docx': ['scrub-content-intact', 'scrub-metadata-clean', 'scrub-structure'],
  viewer: ['viewer-complete'],
};

/**
 * The check the page runs on a PDF (owner's decision, 2 December 2026): is all of the redline's text and
 * expected change colour present in it? It does not hold the PDF back.
 */
export const PDF_COMPLETE: CheckId = 'pdf-complete';

export const OUTPUT_NAME: Record<OutputKind, string> = {
  'tracked-changes': 'Word file with tracked changes',
  'static-redline': 'Word file with the static redline',
  pdf: 'PDF of the static redline',
  'changed-pages-pdf': 'PDF of the changed pages only',
  'pdf-compare': 'PDF comparison redline and exports',
  'annotated-original-pdf': 'Annotated original PDF',
  'issues-list': 'Issues List export',
  'scrubbed-docx': 'Scrubbed Word file (metadata removed)',
  viewer: 'On-screen redline viewer',
};

export interface CheckFailure {
  /** Plain-English explanation of what is wrong. */
  message: string;
  /** Where it went wrong, e.g. "main text, paragraph 4". */
  where?: string;
  /** What the text should have been (an excerpt around the first difference). */
  expected?: string;
  /** What the output contains instead. */
  found?: string;
}

export interface CheckResult {
  id: CheckId;
  /** The plain-English statement being checked, e.g. "Accepting every change reproduces the modified document". */
  title: string;
  passed: boolean;
  /** One line of supporting detail when passed (what was covered). */
  note?: string;
  failure?: CheckFailure;
}

export interface CheckReport {
  /** Which output this report is about. */
  output: OutputKind;
  /** True only if every check passed. The output may be released to the user only then. */
  passed: boolean;
  checks: CheckResult[];
}

export const CHECK_TITLES: Record<CheckId, string> = {
  'accept-all': 'Accepting every change reproduces the modified document',
  'reject-all': 'Rejecting every change reproduces the original document',
  'static-new': 'Taking out the deleted and moved-from text leaves the modified document',
  'static-old': 'Taking out the inserted and moved-to text leaves the original document',
  'no-tracked-changes': 'No tracked changes are left in the static redline',
  'cover-page': 'The cover page names the right files and time, and its counts match the redline',
  formatting: "The text has the modified document's bold, italic, underline, capitals and hidden-text settings",
  'format-marks': 'Formatting and link changes are shaded exactly where they happened, and nowhere else',
  numbering: 'Clause numbers match the modified document',
  completeness: 'Every part of the documents that holds text was checked',
  structure: 'The Word file is structurally sound',
  'pdf-complete': "The PDF holds all of the redline's text",
  'changed-pages-kept': 'Every page of the PDF on which a change is marked is in the changed-pages PDF (for a change in a header or footer: the first page it appears on)',
  'changed-pages-true': 'Every page of the changed-pages PDF is a page of the PDF, unaltered and in order, and its first page says truly which pages it holds',
  'pdf-cmp-orig-coverage': 'All readable text from the original document was accounted for',
  'pdf-cmp-mod-coverage': 'All readable text from the modified document was accounted for',
  'pdf-cmp-ocr-coverage': 'Every scanned or hidden-layer page was scanned by offline OCR',
  'pdf-cmp-consistency': 'Cover-page counts and exported files match the displayed redline',
  'pdf-cmp-boxes': 'Every page highlight box stays inside its page and matches its word',
  'issues-list-structure': 'The Issues List file is structurally sound, has no tracked changes, and uses the required columns',
  'issues-list-fidelity': 'Every quoted word and figure in the Issues List matches the verified redline',
  'scrub-content-intact': 'Every visible word, figure, link, and formatting attribute matches the accepted document',
  'scrub-metadata-clean': 'No targeted metadata, comments, tracked changes, or revision IDs remain',
  'scrub-structure': 'The scrubbed Word file is structurally sound',
  'viewer-complete': 'The pages on screen match the words, order, and clause numbers of the static redline',
};

/** Render a report as the short text file a user can keep with the redline. */
export function reportAsText(report: CheckReport, context: { originalName: string; modifiedName: string; when: Date }): string {
  const lines = [
    'Redline check report',
    `Original: ${context.originalName}`,
    `Modified: ${context.modifiedName}`,
    `Checked: ${context.when.toISOString()}`,
    `Output: ${OUTPUT_NAME[report.output]}`,
    ...(report.output === 'pdf-compare' || report.output === 'annotated-original-pdf'
      ? [`Verification: ${PDF_COMPARE_TIER}`]
      : []),
    `Overall: ${report.passed ? 'all checks passed' : 'FAILED - this output was withheld'}`,
    '',
  ];
  for (const check of report.checks) {
    lines.push(`${check.title}: ${check.passed ? 'passed' : 'FAILED'}`);
    if (check.passed && check.note) lines.push(`  ${check.note}`);
    if (check.failure) {
      lines.push(`  ${check.failure.message}`);
      if (check.failure.where) lines.push(`  Where: ${check.failure.where}`);
      if (check.failure.expected !== undefined) lines.push(`  Expected: ${check.failure.expected}`);
      if (check.failure.found !== undefined) lines.push(`  Found:    ${check.failure.found}`);
    }
  }
  return lines.join('\n') + '\n';
}
