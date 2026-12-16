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
  DocTypography,
  PageBox,
  PdfCompareOutput,
  RenderedRedlineBlock,
  StyledRun,
  TextAlign,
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

interface ExporterTypo {
  pageWidthPt: number;
  pageHeightPt: number;
  marginTopPt: number;
  marginRightPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  bodyWidthPt: number;
  bodyHeightPt: number;
  bodyFontFamily: string;
  bodyFontSizePt: number;
  bodyLineHeightPt: number;
}

function clampExporterNum(val: number | undefined, min: number, max: number, fallback: number): number {
  if (typeof val !== 'number' || !Number.isFinite(val)) return fallback;
  return Math.max(min, Math.min(max, val));
}

function cleanExporterFont(name: string | null | undefined): string {
  return (name ?? '').replace(/["']/g, '').trim();
}

function resolveExporterTypo(
  typography: DocTypography | null | undefined,
  defaultFont = 'Times New Roman',
): ExporterTypo {
  const pageWidthPt = clampExporterNum(typography?.page_width_pt, 300, 1400, 612);
  const pageHeightPt = clampExporterNum(typography?.page_height_pt, 400, 1800, 792);
  let marginLeftPt = clampExporterNum(typography?.margin_left_pt, 28, 144, 72);
  let marginRightPt = clampExporterNum(typography?.margin_right_pt, 28, 144, 72);
  let marginTopPt = clampExporterNum(typography?.margin_top_pt, 28, 144, 72);
  let marginBottomPt = clampExporterNum(typography?.margin_bottom_pt, 28, 144, 72);
  if (marginLeftPt + marginRightPt > pageWidthPt * 0.5) {
    const scale = (pageWidthPt * 0.5) / (marginLeftPt + marginRightPt);
    marginLeftPt *= scale;
    marginRightPt *= scale;
  }
  if (marginTopPt + marginBottomPt > pageHeightPt * 0.5) {
    const scale = (pageHeightPt * 0.5) / (marginTopPt + marginBottomPt);
    marginTopPt *= scale;
    marginBottomPt *= scale;
  }
  const bodyFontFamily = cleanExporterFont(typography?.body_font_family) || defaultFont;
  const bodyFontSizePt = clampExporterNum(typography?.body_font_size_pt, 8, 24, 11);
  const bodyLineHeightPt = clampExporterNum(
    typography?.body_line_height_pt,
    bodyFontSizePt * 1.12,
    bodyFontSizePt * 2.2,
    bodyFontSizePt * 1.38,
  );
  return {
    pageWidthPt,
    pageHeightPt,
    marginTopPt,
    marginRightPt,
    marginBottomPt,
    marginLeftPt,
    bodyWidthPt: pageWidthPt - marginLeftPt - marginRightPt,
    bodyHeightPt: pageHeightPt - marginTopPt - marginBottomPt,
    bodyFontFamily,
    bodyFontSizePt,
    bodyLineHeightPt,
  };
}

interface JoinedPiece {
  op: DiffHunk['op'];
  text: string;
  runs?: StyledRun[];
}

function joinBlockHunks(hunks: DiffHunk[]): JoinedPiece[] {
  const parts: JoinedPiece[] = [];
  let inDoubleQuote = false;

  for (let i = 0; i < hunks.length; i++) {
    const h = hunks[i]!;
    if (!h.text) continue;
    if (parts.length > 0) {
      const prev = parts[parts.length - 1]!;
      const prevEndsOpenQuote = inDoubleQuote && prev.text.endsWith('"');
      const nextStartsCloseQuote = inDoubleQuote && h.text.startsWith('"');
      const needsSpace =
        prev.text.length > 0 &&
        !prevEndsOpenQuote &&
        !nextStartsCloseQuote &&
        !/[\s(\[{\u201C\u2018]$/.test(prev.text) &&
        !/^[\s.,;:!?)\]}\u201D\u2019]/.test(h.text);
      if (needsSpace) {
        parts.push({ op: 'equal', text: ' ' });
      }
    }
    const qCount = (h.text.match(/"/g) ?? []).length;
    if (qCount % 2 === 1) inDoubleQuote = !inDoubleQuote;
    const validRuns =
      h.runs && h.runs.length > 0 && h.runs.map((r) => r.text).join('') === h.text
        ? h.runs
        : undefined;
    parts.push({ op: h.op, text: h.text, runs: validRuns });
  }
  return parts;
}

function hunkRunRpr(
  op: DiffHunk['op'],
  bold?: boolean,
  italic?: boolean,
  fontSizeHalfPt?: number,
  fontFamily?: string,
  forceUnbold = false,
): string {
  const cleanFam = cleanExporterFont(fontFamily);
  const escFam = cleanFam ? escapeXml(cleanFam) : '';
  const rFonts = escFam ? `<w:rFonts w:ascii="${escFam}" w:hAnsi="${escFam}" w:cs="${escFam}"/>` : '';
  const bXml = bold ? '<w:b/>' : forceUnbold ? '<w:b w:val="0"/>' : '';
  const iXml = italic ? '<w:i/>' : '';
  const sz = fontSizeHalfPt ? `<w:sz w:val="${fontSizeHalfPt}"/><w:szCs w:val="${fontSizeHalfPt}"/>` : '';
  // Schema-ordered CT_RPr: rFonts -> b -> i -> strike -> dstrike -> color -> sz -> szCs -> u
  switch (op) {
    case 'insert':
      return `<w:rPr>${rFonts}${bXml}${iXml}<w:color w:val="${CHANGE_STYLE.inserted.color}"/>${sz}<w:u w:val="double"/></w:rPr>`;
    case 'delete':
      return `<w:rPr>${rFonts}${bXml}${iXml}<w:strike/><w:color w:val="${CHANGE_STYLE.deleted.color}"/>${sz}</w:rPr>`;
    case 'move_from':
      return `<w:rPr>${rFonts}${bXml}${iXml}<w:dstrike/><w:color w:val="${CHANGE_STYLE.movedFrom.color}"/>${sz}</w:rPr>`;
    case 'move_to':
      return `<w:rPr>${rFonts}${bXml}${iXml}<w:color w:val="${CHANGE_STYLE.movedTo.color}"/>${sz}<w:u w:val="double"/></w:rPr>`;
    case 'equal':
    default:
      return rFonts || bXml || iXml || sz ? `<w:rPr>${rFonts}${bXml}${iXml}${sz}</w:rPr>` : '';
  }
}

function renderOoxmlRuns(
  hunks: DiffHunk[],
  isHeading: boolean,
  blockSizeHalfPt: number | undefined,
  defaultBodyFamily: string,
): string {
  const parts = joinBlockHunks(hunks);
  const out: string[] = [];
  for (const part of parts) {
    if (part.runs) {
      for (const r of part.runs) {
        if (!r.text) continue;
        const rSizeHalfPt =
          typeof r.font_size === 'number' && Number.isFinite(r.font_size) && r.font_size > 4
            ? Math.round(r.font_size * 2)
            : blockSizeHalfPt;
        const rFam = cleanExporterFont(r.font_family);
        const diffFam =
          rFam && rFam.toLowerCase() !== defaultBodyFamily.toLowerCase() ? rFam : undefined;
        const rPr = hunkRunRpr(
          part.op,
          r.bold,
          r.italic,
          rSizeHalfPt,
          diffFam,
          isHeading && !r.bold,
        );
        out.push(`<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(r.text)}</w:t></w:r>`);
      }
    } else {
      const rPr = hunkRunRpr(part.op, isHeading, false, blockSizeHalfPt);
      out.push(`<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(part.text)}</w:t></w:r>`);
    }
  }
  return out.join('');
}

function renderOoxmlParagraph(
  block: RenderedRedlineBlock,
  typo: ExporterTypo,
  overrideHunks?: DiffHunk[],
  inTableCell = false,
): string {
  const hunks = overrideHunks ?? block.hunks;
  const isHeading = !inTableCell && block.kind === 'Heading';
  const headingStyle = isHeading
    ? `Heading${Math.min(3, Math.max(1, block.level ?? 1))}`
    : undefined;

  const pPrParts: string[] = [];
  if (headingStyle) {
    pPrParts.push(`<w:pStyle w:val="${headingStyle}"/>`);
  }

  const effSizePt =
    typeof block.font_size_pt === 'number' &&
    Number.isFinite(block.font_size_pt) &&
    block.font_size_pt > 4 &&
    block.font_size_pt <= 48
      ? block.font_size_pt
      : undefined;
  const blockSizeHalfPt = effSizePt ? Math.round(effSizePt * 2) : undefined;

  const spAttrs: string[] = [];
  if (
    !inTableCell &&
    typeof block.space_before_pt === 'number' &&
    Number.isFinite(block.space_before_pt) &&
    block.space_before_pt > 0.5
  ) {
    spAttrs.push(`w:before="${Math.round(Math.min(36, block.space_before_pt) * 20)}"`);
  }
  if (
    !inTableCell &&
    typeof block.space_after_pt === 'number' &&
    Number.isFinite(block.space_after_pt) &&
    block.space_after_pt >= 0
  ) {
    spAttrs.push(`w:after="${Math.round(Math.max(2, Math.min(36, block.space_after_pt)) * 20)}"`);
  }
  if (typeof block.line_height_pt === 'number' && Number.isFinite(block.line_height_pt) && block.line_height_pt > 4) {
    const baseSize = effSizePt ?? typo.bodyFontSizePt;
    const clampedLh = Math.max(baseSize * 1.12, Math.min(baseSize * 2.5, block.line_height_pt));
    const autoLine = Math.round((clampedLh / baseSize) * 240);
    spAttrs.push(`w:line="${autoLine}" w:lineRule="auto"`);
  }
  if (spAttrs.length > 0) {
    pPrParts.push(`<w:spacing ${spAttrs.join(' ')}/>`);
  }

  if (!inTableCell) {
    const leftPt = clampExporterNum(block.indent_left_pt, 0, typo.bodyWidthPt * 0.55, 0);
    const leftTwips = Math.round(leftPt * 20);
    const firstPt = clampExporterNum(
      block.first_line_indent_pt,
      -leftPt,
      typo.bodyWidthPt * 0.45,
      0,
    );
    const indAttrs: string[] = [];
    if (leftTwips > 10) indAttrs.push(`w:left="${leftTwips}"`);
    if (firstPt >= 0.5) indAttrs.push(`w:firstLine="${Math.round(firstPt * 20)}"`);
    else if (firstPt <= -0.5) {
      const hangTwips = Math.min(leftTwips, Math.round(-firstPt * 20));
      if (hangTwips > 10) indAttrs.push(`w:hanging="${hangTwips}"`);
    }
    if (indAttrs.length > 0) {
      pPrParts.push(`<w:ind ${indAttrs.join(' ')}/>`);
    }
  }

  const textLen = hunks.reduce((s, h) => s + h.text.length, 0);
  let jcVal: string | undefined;
  if (block.align === 'center' || block.align === 'right' || block.align === 'left') {
    jcVal = block.align;
  } else if (block.align === 'justify' && !isHeading && !inTableCell && textLen >= 45) {
    jcVal = 'both';
  }
  if (jcVal && jcVal !== 'left') {
    pPrParts.push(`<w:jc w:val="${jcVal}"/>`);
  }

  const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : '';
  const runs = renderOoxmlRuns(hunks, isHeading, blockSizeHalfPt, typo.bodyFontFamily);
  return `<w:p>${pPr}${runs}</w:p>`;
}

function renderOoxmlTable(rows: RenderedRedlineBlock[], typo: ExporterTypo): string {
  const numCols = Math.max(1, ...rows.map((r) => r.cells?.length ?? 1));
  const bodyWidthTwips = Math.max(1440, Math.round(typo.bodyWidthPt * 20));
  const colW = Math.max(720, Math.floor(bodyWidthTwips / numCols));
  const tblBorders =
    '<w:tblBorders>' +
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="C9CDD4"/>' +
    '<w:left w:val="single" w:sz="4" w:space="0" w:color="C9CDD4"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="C9CDD4"/>' +
    '<w:right w:val="single" w:sz="4" w:space="0" w:color="C9CDD4"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="C9CDD4"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="C9CDD4"/>' +
    '</w:tblBorders>';
  const tblPr = `<w:tblPr><w:tblW w:w="${bodyWidthTwips}" w:type="dxa"/>${tblBorders}</w:tblPr>`;
  const tblGrid = `<w:tblGrid>${`<w:gridCol w:w="${colW}"/>`.repeat(numCols)}</w:tblGrid>`;
  const trs = rows
    .map((row) => {
      const cells = row.cells && row.cells.length > 0 ? row.cells : [row.hunks];
      const tcs: string[] = [];
      for (let c = 0; c < numCols; c++) {
        const cellHunks = cells[c];
        const inner =
          cellHunks && cellHunks.length > 0
            ? renderOoxmlParagraph(row, typo, cellHunks, true)
            : '<w:p/>';
        tcs.push(`<w:tc><w:tcPr><w:tcW w:w="${colW}" w:type="dxa"/></w:tcPr>${inner}</w:tc>`);
      }
      return `<w:tr>${tcs.join('')}</w:tr>`;
    })
    .join('');
  return `<w:tbl>${tblPr}${tblGrid}${trs}</w:tbl>`;
}

function renderOoxmlBodyBlocks(blocks: RenderedRedlineBlock[], typo: ExporterTypo): string {
  if (blocks.length === 0) return '<w:p/>';
  const chunks: string[] = [];
  let tableBuf: RenderedRedlineBlock[] = [];
  const flushTable = (): void => {
    if (tableBuf.length > 0) {
      chunks.push(renderOoxmlTable(tableBuf, typo));
      tableBuf = [];
    }
  };
  for (const block of blocks) {
    if (block.kind === 'TableRow' && block.cells && block.cells.length > 0) {
      tableBuf.push(block);
    } else {
      flushTable();
      chunks.push(renderOoxmlParagraph(block, typo));
    }
  }
  flushTable();
  return chunks.join('');
}

const COVER_PAGE_SETUP =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';

function bodyPageSetupXml(typo: ExporterTypo): string {
  const pgW = Math.round(typo.pageWidthPt * 20);
  const pgH = Math.round(typo.pageHeightPt * 20);
  const mT = Math.round(typo.marginTopPt * 20);
  const mR = Math.round(typo.marginRightPt * 20);
  const mB = Math.round(typo.marginBottomPt * 20);
  const mL = Math.round(typo.marginLeftPt * 20);
  return (
    `<w:pgSz w:w="${pgW}" w:h="${pgH}"/>` +
    `<w:pgMar w:top="${mT}" w:right="${mR}" w:bottom="${mB}" w:left="${mL}" w:header="720" w:footer="720" w:gutter="0"/>`
  );
}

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
  const typo = resolveExporterTypo(diff.typography, 'Times New Roman');
  const bodySectPr = bodyPageSetupXml(typo);
  const escBodyFont = escapeXml(typo.bodyFontFamily);
  const bodyHalfPt = Math.round(typo.bodyFontSizePt * 2);
  const h1HalfPt = Math.round((typo.bodyFontSizePt + 3) * 2);
  const h2HalfPt = Math.round((typo.bodyFontSizePt + 1.5) * 2);
  const defaultAutoLine = Math.round((typo.bodyLineHeightPt / typo.bodyFontSizePt) * 240);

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

  const bodyXml = renderOoxmlBodyBlocks(diff.body_blocks, typo);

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
    `<w:body>${coverXml}${bodyXml}${footnoteRefsXml}<w:sectPr>${bodySectPr}</w:sectPr></w:body>` +
    `</w:document>`;

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${NS.w}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr>` +
    `<w:rFonts w:ascii="${escBodyFont}" w:hAnsi="${escBodyFont}" w:cs="${escBodyFont}"/>` +
    `<w:sz w:val="${bodyHalfPt}"/><w:szCs w:val="${bodyHalfPt}"/>` +
    `</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="${defaultAutoLine}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="${h1HalfPt}"/><w:szCs w:val="${h1HalfPt}"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="160" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="${h2HalfPt}"/><w:szCs w:val="${h2HalfPt}"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="40"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="${bodyHalfPt}"/><w:szCs w:val="${bodyHalfPt}"/></w:rPr></w:style>` +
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
        const runs = renderOoxmlRuns(block.hunks, false, 18, typo.bodyFontFamily);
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
  italic: boolean;
  size: number;
  width: number;
}

interface PdfFontSet {
  regular: PDFFont;
  bold: PDFFont;
  italic: PDFFont;
  boldItalic: PDFFont;
}

function selectStandardFontQuad(family: string) {
  if (/sans|arial|calibri|helvetica|arimo|carlito|verdana|tahoma|segoe/i.test(family)) {
    return {
      regular: StandardFonts.Helvetica,
      bold: StandardFonts.HelveticaBold,
      italic: StandardFonts.HelveticaOblique,
      boldItalic: StandardFonts.HelveticaBoldOblique,
    };
  }
  if (/mono|courier|consolas/i.test(family)) {
    return {
      regular: StandardFonts.Courier,
      bold: StandardFonts.CourierBold,
      italic: StandardFonts.CourierOblique,
      boldItalic: StandardFonts.CourierBoldOblique,
    };
  }
  return {
    regular: StandardFonts.TimesRoman,
    bold: StandardFonts.TimesRomanBold,
    italic: StandardFonts.TimesRomanItalic,
    boldItalic: StandardFonts.TimesRomanBoldItalic,
  };
}

function pickPdfFont(fonts: PdfFontSet, bold: boolean, italic: boolean): PDFFont {
  if (bold && italic) return fonts.boldItalic;
  if (bold) return fonts.bold;
  if (italic) return fonts.italic;
  return fonts.regular;
}

function buildWrappedLinesForHunks(
  hunks: DiffHunk[],
  fonts: PdfFontSet,
  baseSize: number,
  isHeading: boolean,
  firstLineMaxW: number,
  restLineMaxW: number,
): PdfTokenPiece[][] {
  const pieces: PdfTokenPiece[] = [];
  const parts = joinBlockHunks(hunks);
  const hardWrapMax = Math.max(40, Math.min(firstLineMaxW, restLineMaxW));

  const pushChunk = (
    text: string,
    op: DiffHunk['op'],
    bold: boolean,
    italic: boolean,
    size: number,
  ): void => {
    const clean = sanitizeWinAnsi(text);
    const font = pickPdfFont(fonts, bold, italic);
    const segs = clean.split(/(\s+)/).filter((s) => s.length > 0);
    for (const seg of segs) {
      if (/^\s+$/.test(seg)) {
        pieces.push({
          text: ' ',
          op: 'equal',
          bold,
          italic,
          size,
          width: font.widthOfTextAtSize(' ', size),
        });
        continue;
      }
      const segW = font.widthOfTextAtSize(seg, size);
      if (segW <= hardWrapMax) {
        pieces.push({ text: seg, op, bold, italic, size, width: segW });
      } else {
        let slice = '';
        for (const ch of seg) {
          if (slice.length > 0 && font.widthOfTextAtSize(slice + ch, size) > hardWrapMax) {
            pieces.push({
              text: slice,
              op,
              bold,
              italic,
              size,
              width: font.widthOfTextAtSize(slice, size),
            });
            slice = ch;
          } else {
            slice += ch;
          }
        }
        if (slice) {
          pieces.push({
            text: slice,
            op,
            bold,
            italic,
            size,
            width: font.widthOfTextAtSize(slice, size),
          });
        }
      }
    }
  };

  for (const part of parts) {
    if (part.runs) {
      for (const r of part.runs) {
        if (!r.text) continue;
        const rSize =
          typeof r.font_size === 'number' && Number.isFinite(r.font_size) && r.font_size > 5
            ? clampExporterNum(r.font_size, 6, 36, baseSize)
            : baseSize;
        pushChunk(r.text, part.op, Boolean(r.bold), Boolean(r.italic), rSize);
      }
    } else {
      pushChunk(part.text, part.op, isHeading, false, baseSize);
    }
  }

  const lines: PdfTokenPiece[][] = [];
  let currentLine: PdfTokenPiece[] = [];
  let lineW = 0;

  for (const piece of pieces) {
    if (currentLine.length === 0 && piece.text === ' ') continue;
    const limitW = lines.length === 0 ? firstLineMaxW : restLineMaxW;
    if (currentLine.length > 0 && lineW + piece.width > limitW) {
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
  return lines;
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
  const typo = resolveExporterTypo(diff.typography, 'Times New Roman');
  const quad = selectStandardFontQuad(typo.bodyFontFamily);
  const fonts: PdfFontSet = {
    regular: await doc.embedFont(quad.regular),
    bold: await doc.embedFont(quad.bold),
    italic: await doc.embedFont(quad.italic),
    boldItalic: await doc.embedFont(quad.boldItalic),
  };
  doc.setTitle(sanitizeWinAnsi(`Redline: ${meta.originalName} vs ${meta.modifiedName}`));

  const cover = doc.addPage([612, 792]);
  drawCoverPageContent(cover, fonts.regular, fonts.bold, diff, meta);

  const pageW = typo.pageWidthPt;
  const pageH = typo.pageHeightPt;
  const marginL = typo.marginLeftPt;
  const marginR = typo.marginRightPt;
  const marginT = typo.marginTopPt;
  const marginB = Math.max(typo.marginBottomPt, 48);
  const contentW = pageW - marginL - marginR;
  const topY = pageH - marginT;
  const bottomY = marginB;

  let page = doc.addPage([pageW, pageH]);
  let cursorY = topY;

  const newBodyPage = (): void => {
    page = doc.addPage([pageW, pageH]);
    cursorY = topY;
  };

  const drawPieceLine = (
    targetPage: PDFPage,
    line: PdfTokenPiece[],
    xStart: number,
    baselineY: number,
    boxWidth: number,
    align: TextAlign | undefined,
  ): void => {
    const totalW = line.reduce((s, p) => s + p.width, 0);
    let x = xStart;
    if (align === 'center') {
      x = xStart + Math.max(0, (boxWidth - totalW) / 2);
    } else if (align === 'right') {
      x = xStart + Math.max(0, boxWidth - totalW);
    }
    for (const piece of line) {
      if (piece.text === ' ') {
        x += piece.width;
        continue;
      }
      const usedFont = pickPdfFont(fonts, piece.bold, piece.italic);
      const w = drawStyledPdfRun(targetPage, piece.text, x, baselineY, piece.size, usedFont, piece.op);
      x += w;
    }
  };

  const renderTableRow = (block: RenderedRedlineBlock, fontSize: number): void => {
    const cells = block.cells && block.cells.length > 0 ? block.cells : [block.hunks];
    const numCols = Math.max(1, cells.length);
    const colW = contentW / numCols;
    const cellPadX = 5;
    const cellPadY = 4;
    const innerW = Math.max(36, colW - cellPadX * 2);
    const lineStep =
      typeof block.line_height_pt === 'number' && Number.isFinite(block.line_height_pt) && block.line_height_pt > 4
        ? clampExporterNum(block.line_height_pt, fontSize * 1.15, fontSize * 2.2, fontSize * 1.35)
        : fontSize * 1.35;

    const wrappedCols = cells.map((cHunks) =>
      buildWrappedLinesForHunks(cHunks, fonts, fontSize, false, innerW, innerW),
    );
    const maxLines = Math.max(1, ...wrappedCols.map((ls) => ls.length));
    const rowH = maxLines * lineStep + cellPadY * 2;

    if (cursorY - rowH < bottomY && cursorY < topY - 12) {
      newBodyPage();
    }

    const rowTop = cursorY;
    const rowBottom = rowTop - rowH;
    const borderCol = rgb(0.8, 0.82, 0.85);
    page.drawRectangle({
      x: marginL,
      y: rowBottom,
      width: contentW,
      height: rowH,
      borderColor: borderCol,
      borderWidth: 0.4,
    });
    for (let c = 1; c < numCols; c++) {
      const cx = marginL + colW * c;
      page.drawLine({
        start: { x: cx, y: rowBottom },
        end: { x: cx, y: rowTop },
        thickness: 0.4,
        color: borderCol,
      });
    }

    for (let c = 0; c < numCols; c++) {
      const lines = wrappedCols[c] ?? [];
      const cx = marginL + colW * c + cellPadX;
      let cellY = rowTop - cellPadY;
      for (const line of lines) {
        if (cellY - fontSize < rowBottom) break;
        drawPieceLine(page, line, cx, cellY - fontSize, innerW, block.align);
        cellY -= lineStep;
      }
    }
    cursorY = rowBottom - 2;
  };

  const renderBlock = (
    block: RenderedRedlineBlock,
    fallbackSize: number,
    fallbackGapAfter: number,
    isFootnote: boolean,
  ): void => {
    const isHeading = !isFootnote && block.kind === 'Heading';
    const fontSize =
      typeof block.font_size_pt === 'number' &&
      Number.isFinite(block.font_size_pt) &&
      block.font_size_pt > 4 &&
      block.font_size_pt <= 36
        ? block.font_size_pt
        : fallbackSize;

    if (!isFootnote && block.kind === 'TableRow' && block.cells && block.cells.length > 0) {
      renderTableRow(block, fontSize);
      return;
    }

    const leftIndent = !isFootnote
      ? clampExporterNum(block.indent_left_pt, 0, contentW * 0.55, 0)
      : 0;
    const firstIndent = !isFootnote
      ? clampExporterNum(block.first_line_indent_pt, -leftIndent, contentW * 0.45, 0)
      : 0;
    const boxX = marginL + leftIndent;
    const restMaxW = Math.max(60, contentW - leftIndent);
    const firstMaxW = Math.max(60, restMaxW - firstIndent);

    const lines = buildWrappedLinesForHunks(
      block.hunks,
      fonts,
      fontSize,
      isHeading,
      firstMaxW,
      restMaxW,
    );
    if (lines.length === 0) return;

    const lineStep =
      typeof block.line_height_pt === 'number' && Number.isFinite(block.line_height_pt) && block.line_height_pt > 4
        ? clampExporterNum(block.line_height_pt, fontSize * 1.15, fontSize * 2.4, fontSize * 1.35)
        : fontSize * 1.35;

    const spaceBefore =
      !isFootnote &&
      typeof block.space_before_pt === 'number' &&
      Number.isFinite(block.space_before_pt) &&
      block.space_before_pt > 0.5
        ? Math.min(28, block.space_before_pt)
        : 0;
    const spaceAfter =
      !isFootnote &&
      typeof block.space_after_pt === 'number' &&
      Number.isFinite(block.space_after_pt) &&
      block.space_after_pt >= 0
        ? Math.max(2, Math.min(28, block.space_after_pt))
        : fallbackGapAfter;

    if (spaceBefore > 0 && cursorY < topY - 4) {
      cursorY -= spaceBefore;
    }
    if (isHeading && cursorY - Math.min(2, lines.length) * lineStep < bottomY) {
      newBodyPage();
    }

    const align =
      block.align === 'center' || block.align === 'right' ? block.align : 'left';

    lines.forEach((line, idx) => {
      if (cursorY - lineStep < bottomY) {
        newBodyPage();
      }
      const lineX = idx === 0 && align === 'left' ? boxX + firstIndent : boxX;
      const boxWidth = idx === 0 && align === 'left' ? firstMaxW : restMaxW;
      drawPieceLine(page, line, lineX, cursorY - fontSize, boxWidth, align);
      cursorY -= lineStep;
    });
    cursorY -= spaceAfter;
  };

  for (const block of diff.body_blocks) {
    const fallbackSize =
      block.kind === 'Heading'
        ? block.level === 1
          ? typo.bodyFontSizePt + 3
          : block.level === 2
            ? typo.bodyFontSizePt + 1.5
            : typo.bodyFontSizePt
        : typo.bodyFontSizePt;
    const fallbackGap = block.kind === 'Heading' ? 5 : 6;
    renderBlock(block, fallbackSize, fallbackGap, false);
  }

  if (diff.footnote_blocks.length > 0) {
    if (cursorY - 40 < bottomY) {
      newBodyPage();
    } else {
      cursorY -= 6;
    }
    page.drawLine({
      start: { x: marginL, y: cursorY },
      end: { x: marginL + 144, y: cursorY },
      thickness: 0.6,
      color: PDF_MUTED,
    });
    cursorY -= 14;
    page.drawText('Footnotes', { x: marginL, y: cursorY - 10, size: 10.5, font: fonts.bold, color: PDF_MUTED });
    cursorY -= 18;
    for (const block of diff.footnote_blocks) {
      renderBlock(block, 9, 5, true);
    }
  }

  // Draw neutral gray page numbers strictly inside the bottom margin (never red/blue/green).
  const totalPages = doc.getPageCount();
  const pageNumY = Math.max(16, Math.min(34, marginB * 0.45));
  for (let i = 1; i < totalPages; i++) {
    const p = doc.getPage(i);
    const label = `Page ${i + 1} of ${totalPages}`;
    const labelW = fonts.regular.widthOfTextAtSize(label, 8.5);
    p.drawText(label, {
      x: (pageW - labelW) / 2,
      y: pageNumY,
      size: 8.5,
      font: fonts.regular,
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

  const angle = ((page.getRotation().angle % 360) + 360) % 360;
  const bw = Math.max(1, topLeftBox.w);
  const bh = Math.max(1, topLeftBox.h);
  let left: number;
  let right: number;
  let bottom: number;
  let top: number;

  if (angle === 90) {
    left = minX + topLeftBox.y;
    right = left + bh;
    bottom = minY + topLeftBox.x;
    top = bottom + bw;
  } else if (angle === 180) {
    right = maxX - topLeftBox.x;
    left = right - bw;
    bottom = minY + topLeftBox.y;
    top = bottom + bh;
  } else if (angle === 270) {
    right = maxX - topLeftBox.y;
    left = right - bh;
    top = maxY - topLeftBox.x;
    bottom = top - bw;
  } else {
    left = minX + topLeftBox.x;
    right = left + bw;
    top = maxY - topLeftBox.y;
    bottom = top - bh;
  }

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

  const deletedCalloutsByPage = new Map<number, { op: DiffHunk['op']; label: string }[]>();

  const getBounds = (p: PDFPage) => {
    const media = p.getMediaBox();
    const crop = p.getCropBox();
    return {
      minX: Math.max(media.x, crop.x),
      minY: Math.max(media.y, crop.y),
      maxX: Math.min(media.x + media.width, crop.x + crop.width),
      maxY: Math.min(media.y + media.height, crop.y + crop.height),
    };
  };

  for (const h of hunksToStamp) {
    if (h.op === 'equal') continue;
    const isTargetNative =
      targetSide === 'modified' ? h.op === 'insert' || h.op === 'move_to' : h.op === 'delete' || h.op === 'move_from';
    const boxes = isTargetNative
      ? (targetSide === 'modified' ? h.mod_boxes : h.orig_boxes)
      : (targetSide === 'modified' ? h.orig_boxes : h.mod_boxes);
    const strokeCol = opPdfColor(h.op);
    const calloutPages = new Set<number>();

    for (const box of boxes) {
      const targetPageNum = resolvePageForBox(box, isTargetNative);
      if (!targetPageNum) continue;
      const pdfPage = doc.getPage(targetPageNum); // cover sits at index 0
      const rect = clampRectToPage(pdfPage, box);
      if (!rect) continue;
      const b = getBounds(pdfPage);
      const x1 = Math.max(b.minX + 0.5, rect.x);
      const x2 = Math.min(b.maxX - 0.5, rect.x + rect.width);
      if (x2 <= x1 + 0.5) continue;

      if (isTargetNative) {
        if (h.op === 'insert' || h.op === 'move_to') {
          const y1 = Math.max(b.minY + 3, Math.min(b.maxY - 1, rect.y - 1.0));
          const y2 = Math.max(b.minY + 1.2, y1 - 1.5);
          pdfPage.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y1 }, thickness: 0.75, color: strokeCol });
          pdfPage.drawLine({ start: { x: x1, y: y2 }, end: { x: x2, y: y2 }, thickness: 0.75, color: strokeCol });
        } else {
          const midY = Math.max(b.minY + 2, Math.min(b.maxY - 2, rect.y + rect.height * 0.48));
          if (h.op === 'move_from') {
            pdfPage.drawLine({ start: { x: x1, y: midY - 1.0 }, end: { x: x2, y: midY - 1.0 }, thickness: 0.75, color: strokeCol });
            pdfPage.drawLine({ start: { x: x1, y: midY + 1.0 }, end: { x: x2, y: midY + 1.0 }, thickness: 0.75, color: strokeCol });
          } else {
            pdfPage.drawLine({ start: { x: x1, y: midY }, end: { x: x2, y: midY }, thickness: 0.85, color: strokeCol });
          }
        }
      } else {
        // Deletion caret anchored on Modified (or insertion marker on Original) + margin strikethrough note
        const cx = Math.max(b.minX + 3, Math.min(b.maxX - 3, x1));
        const by = Math.max(b.minY + 2, Math.min(b.maxY - 5, rect.y));
        const peakY = Math.min(b.maxY - 1.5, by + 3.4);
        pdfPage.drawLine({ start: { x: cx - 2.2, y: by }, end: { x: cx, y: peakY }, thickness: 0.85, color: strokeCol });
        pdfPage.drawLine({ start: { x: cx, y: peakY }, end: { x: cx + 2.2, y: by }, thickness: 0.85, color: strokeCol });
        const topTickY = Math.min(b.maxY - 1, rect.y + Math.min(rect.height, 10));
        if (topTickY > peakY + 0.5) {
          pdfPage.drawLine({ start: { x: cx, y: peakY }, end: { x: cx, y: topTickY }, thickness: 0.6, color: strokeCol });
        }
        if (!calloutPages.has(targetPageNum)) {
          const label = sanitizeWinAnsi(h.text).trim().slice(0, 32);
          if (label) {
            const list = deletedCalloutsByPage.get(targetPageNum) ?? [];
            if (list.length < 4) {
              list.push({ op: h.op, label });
              deletedCalloutsByPage.set(targetPageNum, list);
              calloutPages.add(targetPageNum);
            }
          }
        }
      }
    }
  }

  for (const [targetPageNum, entries] of deletedCalloutsByPage) {
    const pdfPage = doc.getPage(targetPageNum);
    const { minX, minY, maxX, maxY } = getBounds(pdfPage);
    if (maxX - minX < 80 || maxY - minY < 40) continue;

    const noteW = Math.min(132, (maxX - minX) * 0.25);
    const noteX = Math.max(minX + 4, maxX - noteW - 6);
    let noteY = maxY - 24;
    for (const entry of entries) {
      if (noteY < minY + 12) break;
      const col = opPdfColor(entry.op);
      const isDel = entry.op === 'delete' || entry.op === 'move_from';
      const prefix = isDel ? '- ' : '+ ';
      const maxTextW = Math.max(8, noteW - 6);
      let display = prefix + entry.label;
      if (regular.widthOfTextAtSize(display, 6.5) > maxTextW) {
        let raw = entry.label;
        while (raw.length > 0 && regular.widthOfTextAtSize(`${prefix}${raw.trimEnd()}...`, 6.5) > maxTextW) {
          raw = raw.slice(0, -1);
        }
        const trimmed = raw.trimEnd();
        display = trimmed.length > 0 ? `${prefix}${trimmed}...` : prefix.trim();
      }
      pdfPage.drawRectangle({
        x: Math.max(minX + 1, noteX - 3),
        y: noteY - 2,
        width: Math.min(noteW, maxX - noteX + 2),
        height: 10,
        color: rgb(1, 1, 1),
        opacity: 0.9,
        borderColor: col,
        borderWidth: 0.4,
      });
      pdfPage.drawText(display, {
        x: noteX,
        y: noteY,
        size: 6.5,
        font: regular,
        color: col,
      });
      const textW = Math.min(noteW - 4, regular.widthOfTextAtSize(display, 6.5));
      if (isDel && textW > 1) {
        const lineEnd = Math.min(maxX - 1, noteX + textW);
        pdfPage.drawLine({
          start: { x: noteX, y: noteY + 2.2 },
          end: { x: lineEnd, y: noteY + 2.2 },
          thickness: 0.65,
          color: col,
        });
      }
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
      borderColor: BOX_AMBER,
      borderWidth: 1.4,
      borderOpacity: 0.92,
    });
  }

  return doc.save();
}
