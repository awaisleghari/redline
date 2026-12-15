/**
 * 100%-local browser document exporters for Phase 1 (PDF↔PDF and Word↔PDF).
 * Produces:
 *   - Word Static Redline (.docx) via JSZip with Litera colors and zero tracked changes
 *   - Flowing Redline PDF via pdf-lib with cover page + actual underline/strike strokes
 *   - Annotated Original PDF via pdf-lib with prepended cover page + clamped box highlights
 *
 * Producer-only module: shares zero code with `src/checker/` beyond `src/common/`.
 */
import { PDFDocument, StandardFonts, rgb, type PDFFont, type PDFPage, type RGB } from 'pdf-lib';
import { NS } from '../common/namespaces';
import { zip } from '../common/zip';
import {
  ACCEPTED_NOTE,
  COVER_STYLE,
  LEGEND,
  coverStylesXml,
} from './cover-page';
import type {
  DiffHunk,
  PageBox,
  PdfCompareOutput,
  RenderedRedlineBlock,
  VisualDiffBox,
} from './pdf-protocol';
import { CHANGE_STYLE } from './static-redline';

export const PDF_COMPARE_VERIFICATION_LINE =
  'Verification: Character & Visual Coverage Verified (Layout Reconstructed)';

export interface PdfExportMeta {
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  trackedChangesIn?: 'original' | 'modified' | 'both';
  visualChangeCount?: number;
  /** Which uploaded PDF is stamped by `buildAnnotatedOriginalPdf` (`'modified'` by default). */
  targetSide?: 'original' | 'modified';
}

const WINANSI_MAP: Record<string, string> = {
  '\u00A0': ' ',
  '\u2002': ' ',
  '\u2003': ' ',
  '\u2009': ' ',
  '\u200B': '',
  '\u2010': '-',
  '\u2011': '-',
  '\u2012': '-',
  '\u2013': '-',
  '\u2014': '--',
  '\u2015': '--',
  '\u2018': "'",
  '\u2019': "'",
  '\u201A': ',',
  '\u201C': '"',
  '\u201D': '"',
  '\u201E': '"',
  '\u2022': '*',
  '\u2026': '...',
  '\u2032': "'",
  '\u2033': '"',
  '\u2122': '(TM)',
  '\u2190': '<-',
  '\u2192': '->',
  '\u2194': '<->',
  '\u2212': '-',
  '\u2264': '<=',
  '\u2265': '>=',
  '\u2260': '!=',
  '\u20AC': 'EUR ',
  '\uFB01': 'fi',
  '\uFB02': 'fl',
  '\uFB00': 'ff',
  '\uFB03': 'ffi',
  '\uFB04': 'ffl',
};

/**
 * Sanitizes Unicode strings so pdf-lib's StandardFonts (WinAnsi encoding)
 * never throw on smart typography, arrows, emojis, or unsupported scripts.
 */
export function sanitizeWinAnsi(text: string): string {
  let out = '';
  for (const ch of text) {
    const mapped = WINANSI_MAP[ch];
    if (mapped !== undefined) {
      out += mapped;
      continue;
    }
    const code = ch.codePointAt(0) ?? 0x20;
    if (code === 0x09 || code === 0x0a || code === 0x0d) {
      out += ' ';
    } else if ((code >= 0x20 && code <= 0x7e) || (code >= 0xa0 && code <= 0xff)) {
      out += ch;
    } else {
      out += '?';
    }
  }
  return out;
}

function stripIllegalXmlChars(text: string): string {
  // Keep valid XML 1.0 chars: #x9 | #xA | #xD | [#x20-#xD7FF] | [#xE000-#xFFFD]
  let out = '';
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0;
    if (
      cp === 0x09 ||
      cp === 0x0a ||
      cp === 0x0d ||
      (cp >= 0x20 && cp <= 0xd7ff) ||
      (cp >= 0xe000 && cp <= 0xfffd) ||
      (cp >= 0x10000 && cp <= 0x10ffff)
    ) {
      out += ch;
    }
  }
  return out;
}

function escapeXml(text: string): string {
  return stripIllegalXmlChars(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function joinBlockHunks(hunks: DiffHunk[]): { op: DiffHunk['op']; text: string }[] {
  const parts: { op: DiffHunk['op']; text: string }[] = [];
  for (let i = 0; i < hunks.length; i++) {
    const h = hunks[i]!;
    if (!h.text) continue;
    if (parts.length > 0) {
      const prev = parts[parts.length - 1]!;
      const needsSpace =
        prev.text.length > 0 &&
        !/[\s(\[{\u201C\u2018]$/.test(prev.text) &&
        !/^[\s.,;:!?)\]}\u201D\u2019]/.test(h.text);
      if (needsSpace) {
        parts.push({ op: 'equal', text: ' ' });
      }
    }
    parts.push({ op: h.op, text: h.text });
  }
  return parts;
}

function hunkRunRpr(op: DiffHunk['op'], headingBold = false, fontSizeHalfPt?: number): string {
  const sz = fontSizeHalfPt ? `<w:sz w:val="${fontSizeHalfPt}"/><w:szCs w:val="${fontSizeHalfPt}"/>` : '';
  const bold = headingBold ? '<w:b/>' : '';
  // Schema-ordered CT_RPr: b -> strike -> dstrike -> color -> sz -> szCs -> u
  switch (op) {
    case 'insert':
      return `<w:rPr>${bold}<w:color w:val="${CHANGE_STYLE.inserted.color}"/>${sz}<w:u w:val="double"/></w:rPr>`;
    case 'delete':
      return `<w:rPr>${bold}<w:strike/><w:color w:val="${CHANGE_STYLE.deleted.color}"/>${sz}</w:rPr>`;
    case 'move_from':
      return `<w:rPr>${bold}<w:dstrike/><w:color w:val="${CHANGE_STYLE.movedFrom.color}"/>${sz}</w:rPr>`;
    case 'move_to':
      return `<w:rPr>${bold}<w:color w:val="${CHANGE_STYLE.movedTo.color}"/>${sz}<w:u w:val="double"/></w:rPr>`;
    case 'equal':
    default:
      return headingBold || sz ? `<w:rPr>${bold}${sz}</w:rPr>` : '';
  }
}

function renderOoxmlParagraph(block: RenderedRedlineBlock, fontSizeHalfPt?: number): string {
  const headingStyle =
    block.kind === 'Heading'
      ? `Heading${Math.min(3, Math.max(1, block.level ?? 1))}`
      : undefined;
  const pPr = headingStyle ? `<w:pPr><w:pStyle w:val="${headingStyle}"/></w:pPr>` : '';
  const runs = joinBlockHunks(block.hunks)
    .map((part) => {
      const rPr = hunkRunRpr(part.op, block.kind === 'Heading', fontSizeHalfPt);
      return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(part.text)}</w:t></w:r>`;
    })
    .join('');
  return `<w:p>${pPr}${runs}</w:p>`;
}

const COVER_PAGE_SETUP =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';

function coverParagraphXml(style: string, text: string, rPr = ''): string {
  return `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r>${rPr}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

/**
 * Generates a 100%-local Word Static Redline (.docx) with Litera styling
 * and zero tracked-change tags (`w:ins`/`w:del`), compliant with Open XML schemas.
 */
export async function buildStaticRedlineDocx(
  diff: PdfCompareOutput,
  meta: PdfExportMeta,
): Promise<Uint8Array> {
  const hasFootnotes = diff.footnote_blocks.length > 0;

  const coverXml = [
    coverParagraphXml(COVER_STYLE.title, 'Comparison of documents'),
    coverParagraphXml(COVER_STYLE.text, `Original: ${meta.originalName}`),
    coverParagraphXml(COVER_STYLE.text, `Modified: ${meta.modifiedName}`),
    coverParagraphXml(COVER_STYLE.text, `Compared: ${meta.comparedAt}`),
    coverParagraphXml(COVER_STYLE.text, PDF_COMPARE_VERIFICATION_LINE),
    ...(meta.trackedChangesIn
      ? [coverParagraphXml(COVER_STYLE.text, ACCEPTED_NOTE[meta.trackedChangesIn])]
      : []),
    coverParagraphXml(COVER_STYLE.heading, 'Legend'),
    coverParagraphXml(
      COVER_STYLE.text,
      LEGEND.inserted,
      `<w:rPr><w:color w:val="${CHANGE_STYLE.inserted.color}"/><w:u w:val="double"/></w:rPr>`,
    ),
    coverParagraphXml(
      COVER_STYLE.text,
      LEGEND.deleted,
      `<w:rPr><w:strike/><w:color w:val="${CHANGE_STYLE.deleted.color}"/></w:rPr>`,
    ),
    coverParagraphXml(
      COVER_STYLE.text,
      LEGEND.movedFrom,
      `<w:rPr><w:dstrike/><w:color w:val="${CHANGE_STYLE.movedFrom.color}"/></w:rPr>`,
    ),
    coverParagraphXml(
      COVER_STYLE.text,
      LEGEND.movedTo,
      `<w:rPr><w:color w:val="${CHANGE_STYLE.movedTo.color}"/><w:u w:val="double"/></w:rPr>`,
    ),
    coverParagraphXml(COVER_STYLE.heading, 'Changes'),
    coverParagraphXml(COVER_STYLE.text, `Insertions: ${diff.counts.insertions}`),
    coverParagraphXml(COVER_STYLE.text, `Deletions: ${diff.counts.deletions}`),
    coverParagraphXml(COVER_STYLE.text, `Moves: ${diff.counts.moves}`),
    ...(typeof meta.visualChangeCount === 'number'
      ? [coverParagraphXml(COVER_STYLE.text, `Visual differences: ${meta.visualChangeCount}`)]
      : []),
    `<w:p><w:pPr><w:pStyle w:val="${COVER_STYLE.text}"/><w:sectPr>${COVER_PAGE_SETUP}</w:sectPr></w:pPr></w:p>`,
  ].join('');

  const bodyXml =
    diff.body_blocks.length > 0
      ? diff.body_blocks.map((block) => renderOoxmlParagraph(block)).join('')
      : '<w:p/>';

  const footnoteRefsXml = hasFootnotes
    ? `<w:p>${diff.footnote_blocks
        .map(
          (_b, idx) =>
            `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${idx + 1}"/></w:r>`,
        )
        .join('')}</w:p>`
    : '';

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${NS.w}" xmlns:r="${NS.r}">` +
    `<w:body>${coverXml}${bodyXml}${footnoteRefsXml}<w:sectPr>${COVER_PAGE_SETUP}</w:sectPr></w:body>` +
    `</w:document>`;

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${NS.w}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr>` +
    `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
    `<w:sz w:val="22"/><w:szCs w:val="22"/>` +
    `</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="40"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>` +
    coverStylesXml('Normal') +
    `</w:styles>`;

  const docRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${NS.rels}">` +
    `<Relationship Id="rId1" Type="${NS.r}/styles" Target="styles.xml"/>` +
    (hasFootnotes ? `<Relationship Id="rId2" Type="${NS.r}/footnotes" Target="footnotes.xml"/>` : '') +
    `</Relationships>`;

  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${NS.rels}">` +
    `<Relationship Id="rId1" Type="${NS.r}/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;

  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="${NS.contentTypes}">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    (hasFootnotes
      ? `<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`
      : '') +
    `</Types>`;

  const enc = new TextEncoder();
  const entries = new Map<string, Uint8Array>([
    ['[Content_Types].xml', enc.encode(contentTypesXml)],
    ['_rels/.rels', enc.encode(rootRelsXml)],
    ['word/_rels/document.xml.rels', enc.encode(docRelsXml)],
    ['word/document.xml', enc.encode(documentXml)],
    ['word/styles.xml', enc.encode(stylesXml)],
  ]);

  if (hasFootnotes) {
    const fnBodies = diff.footnote_blocks
      .map((block, idx) => {
        const runs = joinBlockHunks(block.hunks)
          .map((part) => {
            const rPr = hunkRunRpr(part.op, false, 18);
            return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(part.text)}</w:t></w:r>`;
          })
          .join('');
        return (
          `<w:footnote w:id="${idx + 1}">` +
          `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>` +
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>` +
          `<w:r><w:rPr><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>` +
          `${runs}</w:p></w:footnote>`
        );
      })
      .join('');
    const footnotesXml =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:footnotes xmlns:w="${NS.w}">` +
      `<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>` +
      `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
      `${fnBodies}</w:footnotes>`;
    entries.set('word/footnotes.xml', enc.encode(footnotesXml));
  }

  return zip(entries);
}

const PDF_BLUE = rgb(0, 0, 1); // #0000FF
const PDF_RED = rgb(1, 0, 0); // #FF0000
const PDF_GREEN = rgb(0, 128 / 255, 0); // #008000
const PDF_BLACK = rgb(0, 0, 0);
const PDF_MUTED = rgb(0.35, 0.35, 0.35);

const BOX_BLUE = rgb(0x55 / 255, 0x85 / 255, 1); // #5585FF
const BOX_RED = rgb(1, 0x5a / 255, 0x5c / 255); // #FF5A5C
const BOX_AMBER = rgb(0xd9 / 255, 0x77 / 255, 0x06 / 255); // #D97706

function opPdfColor(op: DiffHunk['op']): RGB {
  switch (op) {
    case 'insert':
      return PDF_BLUE;
    case 'delete':
      return PDF_RED;
    case 'move_from':
    case 'move_to':
      return PDF_GREEN;
    default:
      return PDF_BLACK;
  }
}

function drawStyledPdfRun(
  page: PDFPage,
  text: string,
  x: number,
  y: number,
  size: number,
  font: PDFFont,
  op: DiffHunk['op'],
): number {
  const color = opPdfColor(op);
  page.drawText(text, { x, y, size, font, color });
  const width = font.widthOfTextAtSize(text, size);
  if (width <= 0.2) return width;

  if (op === 'insert' || op === 'move_to') {
    page.drawLine({ start: { x, y: y - 1.5 }, end: { x: x + width, y: y - 1.5 }, thickness: 0.7, color });
    page.drawLine({ start: { x, y: y - 3.0 }, end: { x: x + width, y: y - 3.0 }, thickness: 0.7, color });
  } else if (op === 'delete') {
    page.drawLine({
      start: { x, y: y + size * 0.3 },
      end: { x: x + width, y: y + size * 0.3 },
      thickness: 0.7,
      color,
    });
  } else if (op === 'move_from') {
    page.drawLine({
      start: { x, y: y + size * 0.23 },
      end: { x: x + width, y: y + size * 0.23 },
      thickness: 0.7,
      color,
    });
    page.drawLine({
      start: { x, y: y + size * 0.39 },
      end: { x: x + width, y: y + size * 0.39 },
      thickness: 0.7,
      color,
    });
  }
  return width;
}

function wrapTextToWidth(text: string, font: PDFFont, size: number, maxWidth: number): string[] {
  const words = sanitizeWinAnsi(text).split(/\s+/).filter(Boolean);
  if (words.length === 0) return [];
  const lines: string[] = [];
  let current = '';

  const pushHard = (word: string): void => {
    let chunk = '';
    for (const ch of word) {
      if (chunk.length > 0 && font.widthOfTextAtSize(chunk + ch, size) > maxWidth) {
        lines.push(chunk);
        chunk = ch;
      } else {
        chunk += ch;
      }
    }
    if (chunk) current = chunk;
  };

  for (const w of words) {
    const candidate = current ? `${current} ${w}` : w;
    if (font.widthOfTextAtSize(candidate, size) <= maxWidth) {
      current = candidate;
    } else if (current) {
      lines.push(current);
      if (font.widthOfTextAtSize(w, size) <= maxWidth) {
        current = w;
      } else {
        current = '';
        pushHard(w);
      }
    } else {
      pushHard(w);
    }
  }
  if (current) lines.push(current);
  return lines;
}

function drawCoverPageContent(
  cover: PDFPage,
  regular: PDFFont,
  bold: PDFFont,
  diff: PdfCompareOutput,
  meta: PdfExportMeta,
): void {
  const { width, height } = cover.getSize();
  const margin = 72;
  const maxWidth = Math.max(120, width - margin * 2);
  let y = height - 72;

  const drawWrapped = (text: string, font: PDFFont, size: number, color: RGB = PDF_BLACK, gapAfter = 4): void => {
    const lines = wrapTextToWidth(text, font, size, maxWidth);
    for (const line of lines) {
      cover.drawText(line, { x: margin, y, size, font, color });
      y -= size + 3;
    }
    y -= gapAfter;
  };

  drawWrapped('Comparison of documents', bold, 16, PDF_BLACK, 8);
  drawWrapped(`Original: ${meta.originalName}`, regular, 10, PDF_BLACK, 2);
  drawWrapped(`Modified: ${meta.modifiedName}`, regular, 10, PDF_BLACK, 2);
  drawWrapped(`Compared: ${meta.comparedAt}`, regular, 10, PDF_BLACK, 2);
  drawWrapped(PDF_COMPARE_VERIFICATION_LINE, bold, 10, PDF_MUTED, 4);
  if (meta.trackedChangesIn) {
    drawWrapped(ACCEPTED_NOTE[meta.trackedChangesIn], regular, 9.5, PDF_MUTED, 4);
  }

  y -= 6;
  drawWrapped('Legend', bold, 11.5, PDF_BLACK, 4);
  const legendEntries: { op: DiffHunk['op']; label: string }[] = [
    { op: 'insert', label: LEGEND.inserted },
    { op: 'delete', label: LEGEND.deleted },
    { op: 'move_from', label: LEGEND.movedFrom },
    { op: 'move_to', label: LEGEND.movedTo },
  ];
  for (const item of legendEntries) {
    drawStyledPdfRun(cover, sanitizeWinAnsi(item.label), margin, y, 10, regular, item.op);
    y -= 16;
  }

  y -= 6;
  drawWrapped('Changes', bold, 11.5, PDF_BLACK, 4);
  drawWrapped(`Insertions: ${diff.counts.insertions}`, regular, 10, PDF_BLACK, 2);
  drawWrapped(`Deletions: ${diff.counts.deletions}`, regular, 10, PDF_BLACK, 2);
  drawWrapped(`Moves: ${diff.counts.moves}`, regular, 10, PDF_BLACK, 2);
  if (typeof meta.visualChangeCount === 'number') {
    drawWrapped(`Visual differences: ${meta.visualChangeCount}`, regular, 10, PDF_BLACK, 2);
  }
}

interface PdfTokenPiece {
  text: string;
  op: DiffHunk['op'];
  bold: boolean;
  size: number;
  width: number;
}

/**
 * Generates a 100%-local paginated Flowing Redline PDF with a cover page,
 * body/footnote sections, Litera colors, and genuine underline/strike strokes
 * compatible with `makeChangedPagesPdf` and `checkChangedPages`.
 */
export async function buildFlowingRedlinePdf(
  diff: PdfCompareOutput,
  meta: PdfExportMeta,
): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const regular = await doc.embedFont(StandardFonts.TimesRoman);
  const bold = await doc.embedFont(StandardFonts.TimesRomanBold);
  doc.setTitle(sanitizeWinAnsi(`Redline: ${meta.originalName} vs ${meta.modifiedName}`));

  const cover = doc.addPage([612, 792]);
  drawCoverPageContent(cover, regular, bold, diff, meta);

  const pageW = 612;
  const pageH = 792;
  const margin = 72;
  const contentW = pageW - margin * 2;
  const topY = pageH - margin;
  const bottomY = margin + 12;

  let page = doc.addPage([pageW, pageH]);
  let cursorY = topY;

  const newBodyPage = (): void => {
    page = doc.addPage([pageW, pageH]);
    cursorY = topY;
  };

  const renderBlock = (block: RenderedRedlineBlock, fontSize: number, extraGap: number): void => {
    const isHeading = block.kind === 'Heading';
    const font = isHeading ? bold : regular;
    const pieces: PdfTokenPiece[] = [];
    const parts = joinBlockHunks(block.hunks);

    for (const part of parts) {
      const clean = sanitizeWinAnsi(part.text);
      const chunks = clean.split(/(\s+)/).filter((s) => s.length > 0);
      for (const chunk of chunks) {
        if (/^\s+$/.test(chunk)) {
          pieces.push({
            text: ' ',
            op: 'equal',
            bold: isHeading,
            size: fontSize,
            width: font.widthOfTextAtSize(' ', fontSize),
          });
          continue;
        }
        const chunkW = font.widthOfTextAtSize(chunk, fontSize);
        if (chunkW <= contentW) {
          pieces.push({
            text: chunk,
            op: part.op,
            bold: isHeading,
            size: fontSize,
            width: chunkW,
          });
        } else {
          // Break ultra-long unspaced tokens so nothing overflows the right margin.
          let slice = '';
          for (const ch of chunk) {
            if (slice.length > 0 && font.widthOfTextAtSize(slice + ch, fontSize) > contentW) {
              pieces.push({
                text: slice,
                op: part.op,
                bold: isHeading,
                size: fontSize,
                width: font.widthOfTextAtSize(slice, fontSize),
              });
              slice = ch;
            } else {
              slice += ch;
            }
          }
          if (slice) {
            pieces.push({
              text: slice,
              op: part.op,
              bold: isHeading,
              size: fontSize,
              width: font.widthOfTextAtSize(slice, fontSize),
            });
          }
        }
      }
    }

    if (pieces.length === 0) return;

    const lines: PdfTokenPiece[][] = [];
    let currentLine: PdfTokenPiece[] = [];
    let lineW = 0;
    for (const piece of pieces) {
      if (currentLine.length === 0 && piece.text === ' ') continue;
      if (currentLine.length > 0 && lineW + piece.width > contentW) {
        while (currentLine.length > 0 && currentLine[currentLine.length - 1]!.text === ' ') {
          currentLine.pop();
        }
        if (currentLine.length > 0) lines.push(currentLine);
        currentLine = piece.text === ' ' ? [] : [piece];
        lineW = piece.text === ' ' ? 0 : piece.width;
      } else {
        currentLine.push(piece);
        lineW += piece.width;
      }
    }
    while (currentLine.length > 0 && currentLine[currentLine.length - 1]!.text === ' ') {
      currentLine.pop();
    }
    if (currentLine.length > 0) lines.push(currentLine);

    const lineStep = fontSize * 1.38;
    if (isHeading && cursorY - Math.min(2, lines.length) * lineStep < bottomY) {
      newBodyPage();
    }

    for (const line of lines) {
      if (cursorY - lineStep < bottomY) {
        newBodyPage();
      }
      let x = margin;
      for (const piece of line) {
        if (piece.text === ' ') {
          x += piece.width;
          continue;
        }
        const usedFont = piece.bold ? bold : regular;
        const w = drawStyledPdfRun(page, piece.text, x, cursorY - fontSize, fontSize, usedFont, piece.op);
        x += w;
      }
      cursorY -= lineStep;
    }
    cursorY -= extraGap;
  };

  for (const block of diff.body_blocks) {
    const size = block.kind === 'Heading' ? 12 : 10.5;
    const gap = block.kind === 'Heading' ? 6 : 7;
    renderBlock(block, size, gap);
  }

  if (diff.footnote_blocks.length > 0) {
    if (cursorY - 40 < bottomY) {
      newBodyPage();
    } else {
      cursorY -= 6;
    }
    page.drawLine({
      start: { x: margin, y: cursorY },
      end: { x: margin + 144, y: cursorY },
      thickness: 0.6,
      color: PDF_MUTED,
    });
    cursorY -= 14;
    page.drawText('Footnotes', { x: margin, y: cursorY - 10, size: 10.5, font: bold, color: PDF_MUTED });
    cursorY -= 18;
    for (const block of diff.footnote_blocks) {
      renderBlock(block, 9, 5);
    }
  }

  // Draw neutral gray page numbers strictly inside the bottom margin (never red/blue/green).
  const totalPages = doc.getPageCount();
  for (let i = 1; i < totalPages; i++) {
    const p = doc.getPage(i);
    const label = `Page ${i + 1} of ${totalPages}`;
    const labelW = regular.widthOfTextAtSize(label, 8.5);
    p.drawText(label, {
      x: (pageW - labelW) / 2,
      y: 36,
      size: 8.5,
      font: regular,
      color: PDF_MUTED,
    });
  }

  return doc.save();
}

function clampRectToPage(
  page: PDFPage,
  topLeftBox: { x: number; y: number; w: number; h: number },
): { x: number; y: number; width: number; height: number } | null {
  const media = page.getMediaBox();
  const crop = page.getCropBox();
  const minX = Math.max(media.x, crop.x);
  const minY = Math.max(media.y, crop.y);
  const maxX = Math.min(media.x + media.width, crop.x + crop.width);
  const maxY = Math.min(media.y + media.height, crop.y + crop.height);
  if (maxX <= minX || maxY <= minY) return null;

  const pageTop = media.y + media.height;
  const left = media.x + topLeftBox.x;
  const right = left + Math.max(1, topLeftBox.w);
  const top = pageTop - topLeftBox.y;
  const bottom = top - Math.max(1, topLeftBox.h);

  const cx1 = Math.max(minX, Math.min(maxX, Math.min(left, right)));
  const cx2 = Math.max(minX, Math.min(maxX, Math.max(left, right)));
  const cy1 = Math.max(minY, Math.min(maxY, Math.min(bottom, top)));
  const cy2 = Math.max(minY, Math.min(maxY, Math.max(bottom, top)));

  if (cx2 - cx1 < 1 || cy2 - cy1 < 1) return null;
  return { x: cx1, y: cy1, width: cx2 - cx1, height: cy2 - cy1 };
}

function buildPageMappingLookup(diff: PdfCompareOutput, targetSide: 'original' | 'modified'): Map<number, number> {
  const map = new Map<number, number>();
  let lastTarget = 1;
  for (const pm of diff.page_map) {
    if (targetSide === 'modified') {
      if (pm.mod_page) lastTarget = pm.mod_page;
      if (pm.orig_page) map.set(pm.orig_page, pm.mod_page ?? lastTarget);
    } else {
      if (pm.orig_page) lastTarget = pm.orig_page;
      if (pm.mod_page) map.set(pm.mod_page, pm.orig_page ?? lastTarget);
    }
  }
  return map;
}

/**
 * Generates Annotated Original PDF: prepends a summary cover page onto the uploaded
 * target PDF and stamps clamped translucent highlight boxes for insertions, deletions,
 * moves, and visual differences. Works cleanly even when `textChanges === 0`.
 */
export async function buildAnnotatedOriginalPdf(
  targetPdfBytes: Uint8Array,
  diff: PdfCompareOutput,
  visualBoxes: VisualDiffBox[],
  meta: PdfExportMeta,
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(targetPdfBytes, { ignoreEncryption: false });
  const regular = await doc.embedFont(StandardFonts.TimesRoman);
  const bold = await doc.embedFont(StandardFonts.TimesRomanBold);

  const targetPageCount = doc.getPageCount();
  doc.insertPage(0, [612, 792]);
  const cover = doc.getPage(0);
  drawCoverPageContent(cover, regular, bold, diff, {
    ...meta,
    visualChangeCount: meta.visualChangeCount ?? visualBoxes.length,
  });

  const targetSide: 'original' | 'modified' = meta.targetSide ?? 'modified';
  const mappedPages = buildPageMappingLookup(diff, targetSide);

  const resolvePageForBox = (box: PageBox, boxBelongsToTarget: boolean): number | null => {
    const rawPage = boxBelongsToTarget ? box.page : (mappedPages.get(box.page) ?? box.page);
    if (!Number.isFinite(rawPage) || rawPage < 1 || rawPage > targetPageCount) return null;
    return Math.trunc(rawPage);
  };

  const allHunks = [...diff.body_hunks, ...diff.footnote_hunks];
  const hunksToStamp: DiffHunk[] =
    allHunks.length > 0
      ? allHunks
      : [
          ...diff.body_blocks.flatMap((b) => b.hunks),
          ...diff.footnote_blocks.flatMap((b) => b.hunks),
        ];

  const deletedCalloutsByPage = new Map<number, string[]>();

  for (const h of hunksToStamp) {
    if (h.op === 'equal') continue;
    const isTargetNative =
      targetSide === 'modified' ? h.op === 'insert' || h.op === 'move_to' : h.op === 'delete' || h.op === 'move_from';
    const boxes = isTargetNative
      ? (targetSide === 'modified' ? h.mod_boxes : h.orig_boxes)
      : (targetSide === 'modified' ? h.orig_boxes : h.mod_boxes);
    const fill = h.op === 'insert' || h.op === 'move_to' ? BOX_BLUE : BOX_RED;

    for (const box of boxes) {
      const targetPageNum = resolvePageForBox(box, isTargetNative);
      if (!targetPageNum) continue;
      const pdfPage = doc.getPage(targetPageNum); // cover sits at index 0
      const rect = clampRectToPage(pdfPage, box);
      if (!rect) continue;

      if (isTargetNative) {
        pdfPage.drawRectangle({
          ...rect,
          color: fill,
          opacity: 0.22,
          borderWidth: 0,
        });
      } else {
        pdfPage.drawRectangle({
          ...rect,
          color: fill,
          opacity: 0.14,
          borderColor: fill,
          borderWidth: 0.6,
          borderOpacity: 0.65,
        });
        const label = sanitizeWinAnsi(h.text).trim().slice(0, 32);
        if (label) {
          const list = deletedCalloutsByPage.get(targetPageNum) ?? [];
          if (list.length < 4) {
            list.push(`${h.op === 'delete' || h.op === 'move_from' ? '-' : '+'} ${label}`);
            deletedCalloutsByPage.set(targetPageNum, list);
          }
        }
      }
    }
  }

  for (const [targetPageNum, labels] of deletedCalloutsByPage) {
    const pdfPage = doc.getPage(targetPageNum);
    const media = pdfPage.getMediaBox();
    const crop = pdfPage.getCropBox();
    const minX = Math.max(media.x, crop.x);
    const minY = Math.max(media.y, crop.y);
    const maxX = Math.min(media.x + media.width, crop.x + crop.width);
    const maxY = Math.min(media.y + media.height, crop.y + crop.height);
    if (maxX - minX < 80 || maxY - minY < 40) continue;

    const noteW = Math.min(130, (maxX - minX) * 0.25);
    const noteX = maxX - noteW - 6;
    let noteY = maxY - 24;
    for (const text of labels) {
      if (noteY < minY + 12) break;
      pdfPage.drawRectangle({
        x: noteX - 2,
        y: noteY - 2,
        width: noteW,
        height: 10,
        color: BOX_RED,
        opacity: 0.14,
      });
      pdfPage.drawText(text, {
        x: noteX,
        y: noteY,
        size: 6.5,
        font: regular,
        color: PDF_RED,
      });
      noteY -= 12;
    }
  }

  for (const vb of visualBoxes) {
    const pageNum = targetSide === 'modified' ? (vb.mod_page ?? vb.orig_page) : (vb.orig_page ?? vb.mod_page);
    if (!pageNum || !Number.isFinite(pageNum) || pageNum < 1 || pageNum > targetPageCount) continue;
    const pdfPage = doc.getPage(Math.trunc(pageNum));
    const rect = clampRectToPage(pdfPage, vb.bbox);
    if (!rect) continue;
    pdfPage.drawRectangle({
      ...rect,
      color: BOX_AMBER,
      opacity: 0.16,
      borderColor: BOX_AMBER,
      borderWidth: 1.5,
      borderOpacity: 0.9,
    });
  }

  return doc.save();
}
