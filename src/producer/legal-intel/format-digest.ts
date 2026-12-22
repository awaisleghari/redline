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

export function formatFiguresDigestPlainText(report: LegalInsightsReport): string {
  const lines = headerLines(report, 'Figures & Dates Digest');
  if (report.figures.length === 0) {
    lines.push('', 'No dollar amounts, percentages, deadlines, dates, or financial ratios were changed in this redline.');
    return lines.join('\n');
  }
  lines.push('');
  for (const f of report.figures) {
    lines.push(
      `• [${CATEGORY_LABEL[f.category]}] ${f.clauseLabel} (p. ${f.page}): ${figureTransition(f.before, f.after)}`,
    );
  }
  return lines.join('\n');
}

export function formatFiguresDigestMarkdown(report: LegalInsightsReport): string {
  const lines = headerLines(report, '## Figures & Dates Digest');
  if (report.figures.length === 0) {
    lines.push('', '_No dollar amounts, percentages, deadlines, dates, or financial ratios were changed in this redline._');
    return lines.join('\n');
  }
  lines.push('', '| Clause | Page | Category | Before | After |', '|---|---:|---|---|---|');
  for (const f of report.figures) {
    lines.push(
      `| ${f.clauseLabel} | ${f.page} | ${CATEGORY_LABEL[f.category]} | ${f.before ?? '—'} | ${f.after ?? '—'} |`,
    );
  }
  return lines.join('\n');
}

export function formatFullInsightsPlainText(report: LegalInsightsReport): string {
  const lines = headerLines(report, 'Redline — Legal Insights Brief');
  if (report.counts.total === 0) {
    lines.push('', 'No findings were flagged across Figures & Dates, Defined Terms, or Cross-References.');
    return lines.join('\n');
  }

  lines.push('', formatFiguresDigestPlainText(report));

  if (report.definedTerms.length > 0) {
    lines.push('', 'Defined-Term Ripples');
    for (const t of report.definedTerms) {
      lines.push(
        `• "${t.term}" (${t.status}) — ${t.definitionClauseLabel} (p. ${t.definitionPage}); used in ${t.usageCount} other clause${t.usageCount === 1 ? '' : 's'}`,
      );
    }
  }

  if (report.crossRefs.length > 0) {
    lines.push('', 'Cross-Reference & Schedule Audit');
    for (const x of report.crossRefs) {
      const sev = x.severity === 'error' ? 'ERROR' : 'WARNING';
      lines.push(`• [${sev}] ${x.referenceText} — ${x.clauseLabel} (p. ${x.page}): ${x.reason}`);
    }
  }

  return lines.join('\n');
}

export function formatFullInsightsMarkdown(report: LegalInsightsReport): string {
  const lines = headerLines(report, '# Redline — Legal Insights Brief');
  if (report.counts.total === 0) {
    lines.push('', '_No findings were flagged across Figures & Dates, Defined Terms, or Cross-References._');
    return lines.join('\n');
  }

  lines.push('', formatFiguresDigestMarkdown(report));

  if (report.definedTerms.length > 0) {
    lines.push('', '## Defined-Term Ripples', '');
    for (const t of report.definedTerms) {
      lines.push(
        `- **"${t.term}"** (${t.status}) — ${t.definitionClauseLabel} (p. ${t.definitionPage}); used in **${t.usageCount}** other clause${t.usageCount === 1 ? '' : 's'}`,
      );
    }
  }

  if (report.crossRefs.length > 0) {
    lines.push('', '## Cross-Reference & Schedule Audit', '');
    for (const x of report.crossRefs) {
      const badge = x.severity === 'error' ? 'ERROR' : 'WARNING';
      lines.push(`- **[${badge}]** ${x.referenceText} — ${x.clauseLabel} (p. ${x.page}): ${x.reason}`);
    }
  }

  return lines.join('\n');
}
