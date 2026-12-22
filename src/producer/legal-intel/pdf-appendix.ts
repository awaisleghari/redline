/**
 * Optional, opt-in (OFF by default in UI) PDF summary appendix appender.
 *
 * Appends a clean Legal Insights summary after the last page of a downloaded
 * PDF redline without modifying any existing page (Owner design decision,
 * 2026-12-21: keep downloaded redlines 100% clean by default).
 */
import { PDFDocument, StandardFonts, rgb, type PDFFont, type PDFPage } from 'pdf-lib';
import { sanitizeWinAnsi } from '../local-exporters';
import type { LegalInsightsDoc, LegalInsightsReport } from './types';

const PAGE_W = 612;
const PAGE_H = 792;
const MARGIN = 54;
const CONTENT_W = PAGE_W - MARGIN * 2;

const COLOR_TEXT = rgb(0.1, 0.11, 0.13);
const COLOR_MUTED = rgb(0.38, 0.4, 0.45);
const COLOR_RULE = rgb(0.82, 0.84, 0.87);
const COLOR_ERR = rgb(0.8, 0.12, 0.12);
const COLOR_WARN = rgb(0.7, 0.44, 0.02);

function splitOversizedToken(token: string, font: PDFFont, size: number, maxWidth: number): string[] {
  const chunks: string[] = [];
  let cur = '';
  for (const ch of token) {
    const candidate = cur + ch;
    if (cur && font.widthOfTextAtSize(candidate, size) > maxWidth) {
      chunks.push(cur);
      cur = ch;
    } else {
      cur = candidate;
    }
  }
  if (cur) chunks.push(cur);
  return chunks;
}

function wrapText(text: string, font: PDFFont, size: number, maxWidth: number): string[] {
  const clean = sanitizeWinAnsi(text).replace(/\s+/g, ' ').trim();
  if (!clean) return [];
  const words = clean.split(' ');
  const lines: string[] = [];
  let cur = '';
  for (const w of words) {
    const candidate = cur ? `${cur} ${w}` : w;
    if (font.widthOfTextAtSize(candidate, size) <= maxWidth) {
      cur = candidate;
    } else {
      if (cur) {
        lines.push(cur);
        cur = '';
      }
      if (font.widthOfTextAtSize(w, size) > maxWidth) {
        const parts = splitOversizedToken(w, font, size, maxWidth);
        for (let i = 0; i < parts.length - 1; i++) lines.push(parts[i]!);
        cur = parts[parts.length - 1] ?? '';
      } else {
        cur = w;
      }
    }
  }
  if (cur) lines.push(cur);
  return lines;
}

/**
 * Append a 1+ page Legal Insights Summary appendix after the last page of
 * `pdfBytes`. Existing pages are never altered.
 */
export async function appendInsightsAppendixToPdf(
  pdfBytes: Uint8Array,
  report: LegalInsightsReport,
  meta?: LegalInsightsDoc['meta'],
): Promise<Uint8Array> {
  const pdf = await PDFDocument.load(pdfBytes);
  const regular = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  let page: PDFPage = pdf.addPage([PAGE_W, PAGE_H]);
  let y = PAGE_H - MARGIN;

  const ensureRoom = (needed: number): void => {
    if (y - needed < MARGIN) {
      page = pdf.addPage([PAGE_W, PAGE_H]);
      y = PAGE_H - MARGIN;
    }
  };

  const drawHeading = (text: string): void => {
    ensureRoom(52);
    y -= 10;
    page.drawText(sanitizeWinAnsi(text), { x: MARGIN, y, size: 12, font: bold, color: COLOR_TEXT });
    y -= 6;
    page.drawLine({ start: { x: MARGIN, y }, end: { x: PAGE_W - MARGIN, y }, thickness: 0.75, color: COLOR_RULE });
    y -= 14;
  };

  const drawWrapped = (text: string, size: number, font: PDFFont, color = COLOR_TEXT, indent = 0): void => {
    const lines = wrapText(text, font, size, CONTENT_W - indent);
    for (const line of lines) {
      ensureRoom(size + 5);
      page.drawText(line, { x: MARGIN + indent, y, size, font, color });
      y -= size + 4;
    }
  };

  // Title block
  page.drawText('Appendix: Legal Insights Summary', { x: MARGIN, y, size: 17, font: bold, color: COLOR_TEXT });
  y -= 20;
  page.drawText('Internal review brief - generated deterministically in your browser (no AI).', {
    x: MARGIN,
    y,
    size: 9.5,
    font: regular,
    color: COLOR_MUTED,
  });
  y -= 14;

  const usedMeta = meta ?? report.meta;
  if (usedMeta?.originalName || usedMeta?.modifiedName) {
    drawWrapped(
      `Original: ${usedMeta.originalName ?? 'Original'}   ->   Modified: ${usedMeta.modifiedName ?? 'Modified'}`,
      9.5,
      regular,
      COLOR_MUTED,
    );
  }
  if (usedMeta?.comparedAt) {
    drawWrapped(`Compared: ${usedMeta.comparedAt}`, 9.5, regular, COLOR_MUTED);
  }
  y -= 8;

  if (report.counts.total === 0) {
    drawWrapped(
      'No dollar amounts, percentages, deadlines, dates, financial ratios, edited defined terms, or broken cross-references were flagged in this redline.',
      10,
      regular,
      COLOR_MUTED,
    );
    return pdf.save();
  }

  // 1. Figures & Dates
  drawHeading(`Figures, Percentages & Deadlines (${report.counts.figures})`);
  if (report.figures.length === 0) {
    drawWrapped('None changed in this redline.', 9.5, regular, COLOR_MUTED, 8);
  } else {
    for (const f of report.figures) {
      const changeText =
        f.before && f.after ? `${f.before} -> ${f.after}` : f.after ? `Added: ${f.after}` : `Deleted: ${f.before ?? ''}`;
      drawWrapped(`[${f.category}] ${f.clauseLabel} (p. ${f.page}): ${changeText}`, 9.5, regular, COLOR_TEXT, 8);
    }
  }

  // 2. Defined-Term Ripples
  drawHeading(`Defined-Term Ripples (${report.counts.definedTerms})`);
  if (report.definedTerms.length === 0) {
    drawWrapped('No defined terms were added, deleted, or modified.', 9.5, regular, COLOR_MUTED, 8);
  } else {
    for (const t of report.definedTerms) {
      const clauseCount = t.usages.length;
      drawWrapped(
        `"${t.term}" (${t.status}) - ${t.definitionClauseLabel} (p. ${t.definitionPage}); used in ${clauseCount} other clause${clauseCount === 1 ? '' : 's'}`,
        9.5,
        regular,
        COLOR_TEXT,
        8,
      );
    }
  }

  // 3. Cross-Reference & Schedule Audit
  drawHeading(`Cross-Reference & Schedule Audit (${report.counts.crossRefs})`);
  if (report.crossRefs.length === 0) {
    drawWrapped('No broken or shifted internal references were found.', 9.5, regular, COLOR_MUTED, 8);
  } else {
    for (const x of report.crossRefs) {
      const label = x.severity === 'error' ? 'ERROR' : 'WARNING';
      drawWrapped(
        `[${label}] ${x.referenceText} - ${x.clauseLabel} (p. ${x.page}): ${x.reason}`,
        9.5,
        regular,
        x.severity === 'error' ? COLOR_ERR : COLOR_WARN,
        8,
      );
    }
  }

  return pdf.save();
}
