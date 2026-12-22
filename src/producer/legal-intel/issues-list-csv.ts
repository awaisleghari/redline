/**
 * 100%-local RFC-4180 CSV exporter for the Pillar 1 Issues List.
 *
 * Includes a UTF-8 BOM so Excel opens accented/French/currency characters
 * cleanly, and applies OWASP CSV formula-injection neutralization to text
 * cells starting with `=`, `+`, `-`, `@`, `\t`, or `\r`.
 */
import type { IssuesListSummary } from './issues-list';

export const ISSUES_LIST_CSV_HEADERS = [
  'Item #',
  'Clause',
  'Page',
  'Original',
  'Modified',
  'Category Tags',
  'Status / Client Notes',
] as const;

const FORMULA_PREFIX_RE = /^[=+\-@\t\r]/;

function neutralizeFormula(value: string): string {
  return FORMULA_PREFIX_RE.test(value) ? `'${value}` : value;
}

function escapeCsvCell(value: string, safeText = true): string {
  const prepared = safeText ? neutralizeFormula(value) : value;
  if (/[",\r\n]/.test(prepared)) {
    return `"${prepared.replace(/"/g, '""')}"`;
  }
  return prepared;
}

export function buildIssuesListCsv(summary: IssuesListSummary): string {
  const lines: string[] = [ISSUES_LIST_CSV_HEADERS.join(',')];

  for (const row of summary.rows) {
    const pageText = row.page === row.endPage ? String(row.page) : `${row.page}-${row.endPage}`;
    lines.push(
      [
        escapeCsvCell(String(row.itemNumber), false),
        escapeCsvCell(row.clauseLabel),
        escapeCsvCell(pageText, false),
        escapeCsvCell(row.originalText),
        escapeCsvCell(row.modifiedText),
        escapeCsvCell(row.tags.join('; ')),
        '',
      ].join(','),
    );
  }

  return `\uFEFF${lines.join('\r\n')}\r\n`;
}

export function buildIssuesListCsvBytes(summary: IssuesListSummary): Uint8Array {
  return new TextEncoder().encode(buildIssuesListCsv(summary));
}
