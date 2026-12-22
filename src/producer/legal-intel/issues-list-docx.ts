/**
 * 100%-local landscape Word Issues List (.docx) exporter.
 *
 * Produces a schema-valid Open XML document with:
 *   - Cover header naming original, modified, comparison time, filter & row count
 *   - Landscape page setup (15840 x 12240 twips, US Letter landscape)
 *   - Repeating 5-column legal table:
 *       Item # | Clause & Page | Summary of Change (Redlined) | Category Tags | Client / Counsel Response
 *   - Litera static run colors (zero <w:ins> / <w:del> tracked changes)
 */
import { NS } from '../../common/namespaces';
import { zip } from '../../common/zip';
import { CHANGE_STYLE } from '../static-redline';
import type { IssuesListRow, IssuesListSummary } from './issues-list';
import type { IntelSpan } from './types';

function stripIllegalXmlChars(text: string): string {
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
    .replace(/"/g, '&quot;');
}

// Column widths in twips summing to 14400 (10 in printable width on 11 in landscape with 0.5 in side margins).
const COL_WIDTHS = [680, 2320, 6100, 2200, 3100] as const;
const TOTAL_WIDTH = COL_WIDTHS.reduce((a, b) => a + b, 0);

const HEADER_TITLES = [
  'Item #',
  'Clause & Page',
  'Summary of Change (Redlined)',
  'Category Tags',
  'Client / Counsel Response',
] as const;

function renderRunXml(text: string, rPrInner: string): string {
  const normalized = text.replace(/\r\n?/g, '\n');
  const parts = normalized.split('\n');
  const rPr = `<w:rPr>${rPrInner}</w:rPr>`;
  return parts
    .map((part, idx) => {
      const br = idx > 0 ? '<w:br/>' : '';
      const segments = part.split('\t');
      const inner = segments
        .map((seg, sIdx) => `${sIdx > 0 ? '<w:tab/>' : ''}<w:t xml:space="preserve">${escapeXml(seg)}</w:t>`)
        .join('');
      return `<w:r>${rPr}${br}${inner}</w:r>`;
    })
    .join('');
}

function renderSpanXml(span: IntelSpan): string {
  if (!span.text) return '';
  const baseFont = '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>';
  const size = '<w:sz w:val="19"/><w:szCs w:val="19"/>';

  if (span.op === 'insert') {
    return renderRunXml(
      span.text,
      `${baseFont}<w:color w:val="${CHANGE_STYLE.inserted.color}"/>${size}<w:u w:val="double"/>`,
    );
  }
  if (span.op === 'delete') {
    return renderRunXml(
      span.text,
      `${baseFont}<w:strike/><w:color w:val="${CHANGE_STYLE.deleted.color}"/>${size}`,
    );
  }
  if (span.op === 'move_from') {
    return renderRunXml(
      span.text,
      `${baseFont}<w:dstrike/><w:color w:val="${CHANGE_STYLE.movedFrom.color}"/>${size}`,
    );
  }
  if (span.op === 'move_to') {
    return renderRunXml(
      span.text,
      `${baseFont}<w:color w:val="${CHANGE_STYLE.movedTo.color}"/>${size}<w:u w:val="double"/>`,
    );
  }
  return renderRunXml(span.text, `${baseFont}<w:color w:val="1A1C20"/>${size}`);
}

function cellXml(width: number, contentParagraphs: string, opts: { fill?: string; vAlign?: 'top' | 'center' } = {}): string {
  const shd = opts.fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${opts.fill}"/>` : '';
  const vAlign = opts.vAlign ? `<w:vAlign w:val="${opts.vAlign}"/>` : '';
  return (
    `<w:tc>` +
    `<w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${shd}${vAlign}</w:tcPr>` +
    `${contentParagraphs}` +
    `</w:tc>`
  );
}

function simplePara(
  text: string,
  opts: {
    style?: string;
    bold?: boolean;
    italic?: boolean;
    color?: string;
    sizeHalfPt?: number;
    align?: 'left' | 'center' | 'right';
    after?: number;
    before?: number;
  } = {},
): string {
  const pPr: string[] = [];
  if (opts.style) pPr.push(`<w:pStyle w:val="${opts.style}"/>`);
  if (opts.after !== undefined || opts.before !== undefined) {
    const b = opts.before !== undefined ? ` w:before="${opts.before}"` : '';
    const a = opts.after !== undefined ? ` w:after="${opts.after}"` : '';
    pPr.push(`<w:spacing${b}${a}/>`);
  }
  if (opts.align && opts.align !== 'left') pPr.push(`<w:jc w:val="${opts.align}"/>`);

  const rPr: string[] = ['<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>'];
  if (opts.bold) rPr.push('<w:b/>');
  if (opts.italic) rPr.push('<w:i/>');
  rPr.push(`<w:color w:val="${opts.color ?? '1A1C20'}"/>`);
  const sz = opts.sizeHalfPt ?? 19;
  rPr.push(`<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`);

  const pPrXml = pPr.length > 0 ? `<w:pPr>${pPr.join('')}</w:pPr>` : '';
  const runXml = text ? renderRunXml(text, rPr.join('')) : '';
  return `<w:p>${pPrXml}${runXml}</w:p>`;
}

function rowXml(row: IssuesListRow): string {
  const pageText = row.page === row.endPage ? `p. ${row.page}` : `pp. ${row.page}–${row.endPage}`;
  const clauseParas =
    simplePara(row.clauseLabel, { bold: true, sizeHalfPt: 18, after: 20 }) +
    simplePara(pageText, { color: '5D626B', sizeHalfPt: 17, after: 0 });

  const redlineRuns = row.spans.map(renderSpanXml).join('');
  const summaryPara = `<w:p><w:pPr><w:spacing w:after="0" w:line="260" w:lineRule="auto"/></w:pPr>${redlineRuns}</w:p>`;

  const tagText = row.tags.join(', ');
  const fill = row.itemNumber % 2 === 0 ? 'F7F8FA' : undefined;

  return (
    `<w:tr><w:trPr><w:cantSplit/></w:trPr>` +
    cellXml(COL_WIDTHS[0], simplePara(String(row.itemNumber), { bold: true, align: 'center', sizeHalfPt: 18, after: 0 }), { fill, vAlign: 'top' }) +
    cellXml(COL_WIDTHS[1], clauseParas, { fill, vAlign: 'top' }) +
    cellXml(COL_WIDTHS[2], summaryPara, { fill, vAlign: 'top' }) +
    cellXml(COL_WIDTHS[3], simplePara(tagText, { color: '2C2F36', sizeHalfPt: 18, after: 0 }), { fill, vAlign: 'top' }) +
    cellXml(COL_WIDTHS[4], simplePara('', { after: 0 }), { fill, vAlign: 'top' }) +
    `</w:tr>`
  );
}

/**
 * Generate a landscape Word `.docx` Issues List table from an `IssuesListSummary`.
 */
export async function buildIssuesListDocx(summary: IssuesListSummary): Promise<Uint8Array> {
  const meta = summary.meta ?? {};
  const filterLabel =
    summary.filter === 'material'
      ? `Material changes only (${summary.rows.length} of ${summary.totalRows} items; ${summary.skippedMinorRows} minor punctuation/spacing edit${summary.skippedMinorRows === 1 ? '' : 's'} omitted)`
      : `All changes (${summary.rows.length} item${summary.rows.length === 1 ? '' : 's'})`;

  const headerBlock = [
    simplePara('Issues List', { style: 'Title', bold: true, sizeHalfPt: 34, color: '111215', after: 60 }),
    simplePara(`Original: ${meta.originalName ?? 'Original document'}`, { sizeHalfPt: 20, color: '2C2F36', after: 30 }),
    simplePara(`Modified: ${meta.modifiedName ?? 'Modified document'}`, { sizeHalfPt: 20, color: '2C2F36', after: 30 }),
    ...(meta.comparedAt
      ? [simplePara(`Compared: ${meta.comparedAt}`, { sizeHalfPt: 20, color: '2C2F36', after: 30 })]
      : []),
    simplePara(`Scope: ${filterLabel}`, { sizeHalfPt: 18, color: '5D626B', italic: true, after: 160 }),
  ].join('');

  const tblGrid = `<w:tblGrid>${COL_WIDTHS.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;
  const tblPr =
    `<w:tblPr>` +
    `<w:tblW w:w="${TOTAL_WIDTH}" w:type="dxa"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="6" w:space="0" w:color="1F2937"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>` +
    `<w:bottom w:val="single" w:sz="6" w:space="0" w:color="1F2937"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D1D5DB"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>` +
    `</w:tblBorders>` +
    `<w:tblCellMar>` +
    `<w:top w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/>` +
    `<w:bottom w:w="90" w:type="dxa"/><w:right w:w="120" w:type="dxa"/>` +
    `</w:tblCellMar>` +
    `</w:tblPr>`;

  const headerRow =
    `<w:tr><w:trPr><w:cantSplit/><w:tblHeader/></w:trPr>` +
    HEADER_TITLES.map((title, idx) =>
      cellXml(
        COL_WIDTHS[idx]!,
        simplePara(title, {
          bold: true,
          color: 'FFFFFF',
          sizeHalfPt: 18,
          align: idx === 0 ? 'center' : 'left',
          after: 0,
        }),
        { fill: '1F2937', vAlign: 'center' },
      ),
    ).join('') +
    `</w:tr>`;

  const bodyContent =
    summary.rows.length === 0
      ? simplePara('No changes matched this Issues List filter.', {
          italic: true,
          color: '5D626B',
          sizeHalfPt: 20,
          before: 120,
          after: 120,
        })
      : `<w:tbl>${tblPr}${tblGrid}${headerRow}${summary.rows.map(rowXml).join('')}</w:tbl>`;

  const footerNote = simplePara(
    'Generated locally in your browser by Redline. No AI was used. Legend: blue double underline = inserted, red strikethrough = deleted, green double strikethrough = moved from, green double underline = moved to.',
    { sizeHalfPt: 16, color: '6B7280', italic: true, before: 140, after: 0 },
  );

  // US Letter landscape: 11 in (15840 twips) x 8.5 in (12240 twips), 0.5 in side margins
  const sectPr =
    `<w:sectPr>` +
    `<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>` +
    `<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="450" w:footer="450" w:gutter="0"/>` +
    `</w:sectPr>`;

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${NS.w}">` +
    `<w:body>${headerBlock}${bodyContent}${footerNote}${sectPr}</w:body>` +
    `</w:document>`;

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${NS.w}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr>` +
    `<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/>` +
    `<w:sz w:val="19"/><w:szCs w:val="19"/>` +
    `</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="80"/></w:pPr></w:pPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:b/><w:sz w:val="34"/><w:szCs w:val="34"/></w:rPr></w:style>` +
    `</w:styles>`;

  const docRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${NS.rels}">` +
    `<Relationship Id="rId1" Type="${NS.r}/styles" Target="styles.xml"/>` +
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
    `</Types>`;

  const enc = new TextEncoder();
  return zip(
    new Map<string, Uint8Array>([
      ['[Content_Types].xml', enc.encode(contentTypesXml)],
      ['_rels/.rels', enc.encode(rootRelsXml)],
      ['word/_rels/document.xml.rels', enc.encode(docRelsXml)],
      ['word/document.xml', enc.encode(documentXml)],
      ['word/styles.xml', enc.encode(stylesXml)],
    ]),
  );
}
