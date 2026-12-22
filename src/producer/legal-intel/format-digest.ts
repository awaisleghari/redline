/**
 * One-click "Copy Digest" formatters (plain text & Markdown) for emailing
 * or pasting Legal Insights summaries to a partner or client.
 */
import type { FigureCategory, LegalInsightsReport } from './types';

const CATEGORY_LABEL: Record<FigureCategory, string> = {
  currency: 'Currency',
  percentage: 'Percentage / bps',
  duration: 'Deadline / Time',
  date: 'Date',
  threshold: 'Ratio / Multiplier',
};

function headerLines(report: LegalInsightsReport, title: string): string[] {
  const lines = [title];
  if (report.meta?.originalName || report.meta?.modifiedName) {
    lines.push(`${report.meta.originalName ?? 'Original'} → ${report.meta.modifiedName ?? 'Modified'}`);
  }
  if (report.meta?.comparedAt) {
    lines.push(`Compared: ${report.meta.comparedAt}`);
  }
  return lines;
}

function figureTransition(before: string | null, after: string | null): string {
  if (before && after) return `${before} → ${after}`;
  if (after) return `Added: ${after}`;
  if (before) return `Deleted: ${before}`;
  return '—';
}

/** No page is given where none is known (the view then says so in words). */
const pageNote = (page: number): string => (page > 0 ? ` (p. ${page})` : '');
const places = (n: number): string => `other place${n === 1 ? '' : 's'}`;

/** The references that no version of the document has a place for are told of, but not as findings about this revision. */
function unfoundNote(report: LegalInsightsReport): string[] {
  const n = report.unfoundBefore.length;
  if (!n) return [];
  return ['', `${n === 1 ? '1 reference' : `${n} references`} could not be checked and ${n === 1 ? 'is' : 'are'} not listed here: no such clause or schedule was found in either version. ${n === 1 ? 'It' : 'They'} may name a law or another document.`];
}

function escapeMdCell(value: string): string {
  return value.replace(/\|/g, '\\|');
}

function figuresPlainBody(report: LegalInsightsReport): string[] {
  if (report.figures.length === 0) {
    return ['No dollar amounts, percentages, deadlines, dates, or financial ratios were changed in this redline.'];
  }
  return report.figures.map(
    (f) => `• [${CATEGORY_LABEL[f.category]}] ${f.clauseLabel}${pageNote(f.page)}: ${figureTransition(f.before, f.after)}`,
  );
}

function figuresMarkdownBody(report: LegalInsightsReport): string[] {
  if (report.figures.length === 0) {
    return ['_No dollar amounts, percentages, deadlines, dates, or financial ratios were changed in this redline._'];
  }
  return [
    '| Clause | Page | Category | Before | After |',
    '|---|---:|---|---|---|',
    ...report.figures.map(
      (f) =>
        `| ${escapeMdCell(f.clauseLabel)} | ${f.page > 0 ? f.page : '—'} | ${CATEGORY_LABEL[f.category]} | ${escapeMdCell(f.before ?? '—')} | ${escapeMdCell(f.after ?? '—')} |`,
    ),
  ];
}

export function formatFiguresDigestPlainText(report: LegalInsightsReport): string {
  return [...headerLines(report, 'Figures & Dates Digest'), '', ...figuresPlainBody(report)].join('\n');
}

export function formatFiguresDigestMarkdown(report: LegalInsightsReport): string {
  return [...headerLines(report, '## Figures & Dates Digest'), '', ...figuresMarkdownBody(report)].join('\n');
}

export function formatFullInsightsPlainText(report: LegalInsightsReport): string {
  const lines = headerLines(report, 'Redline — Legal Insights Brief');
  if (report.counts.total === 0) {
    lines.push('', 'No findings were flagged across Figures & Dates, Defined Terms, or Cross-References.');
    return [...lines, ...unfoundNote(report)].join('\n');
  }

  lines.push('', 'Figures & Dates Digest', ...figuresPlainBody(report));

  if (report.definedTerms.length > 0) {
    lines.push('', 'Defined-Term Ripples');
    for (const t of report.definedTerms) {
      const usedIn = t.usages.length;
      lines.push(
        `• "${t.term}" (${t.status}) — ${t.definitionClauseLabel}${pageNote(t.definitionPage)}; used in ${usedIn} ${places(usedIn)}`,
      );
    }
  }

  if (report.crossRefs.length > 0) {
    lines.push('', 'Cross-Reference & Schedule Audit');
    for (const x of report.crossRefs) {
      const sev = x.severity === 'error' ? 'ERROR' : 'WARNING';
      lines.push(`• [${sev}] ${x.referenceText} — ${x.clauseLabel}${pageNote(x.page)}: ${x.reason}`);
    }
  }

  return [...lines, ...unfoundNote(report)].join('\n');
}

export function formatFullInsightsMarkdown(report: LegalInsightsReport): string {
  const lines = headerLines(report, '# Redline — Legal Insights Brief');
  if (report.counts.total === 0) {
    lines.push('', '_No findings were flagged across Figures & Dates, Defined Terms, or Cross-References._');
    return [...lines, ...unfoundNote(report)].join('\n');
  }

  lines.push('', '## Figures & Dates Digest', '', ...figuresMarkdownBody(report));

  if (report.definedTerms.length > 0) {
    lines.push('', '## Defined-Term Ripples', '');
    for (const t of report.definedTerms) {
      const usedIn = t.usages.length;
      lines.push(
        `- **"${t.term}"** (${t.status}) — ${t.definitionClauseLabel}${pageNote(t.definitionPage)}; used in **${usedIn}** ${places(usedIn)}`,
      );
    }
  }

  if (report.crossRefs.length > 0) {
    lines.push('', '## Cross-Reference & Schedule Audit', '');
    for (const x of report.crossRefs) {
      const badge = x.severity === 'error' ? 'ERROR' : 'WARNING';
      lines.push(`- **[${badge}]** ${x.referenceText} — ${x.clauseLabel}${pageNote(x.page)}: ${x.reason}`);
    }
  }

  return [...lines, ...unfoundNote(report)].join('\n');
}
