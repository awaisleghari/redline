/**
 * Producer: the cover page of the static redline. Plain and professional, in
 * the document's own body font (its styles are based on the document's
 * default paragraph style).
 *
 * The cover page sits in a section of its own, before the document, so the
 * document's headers, footers and page numbering are untouched by it.
 */
import { CHANGE_STYLE, DELETED_COLOR, FORMAT_CHANGE_FILL, INSERTED_COLOR, OLD_NUMBER_STYLE, PARAGRAPH_SIGN, PARAGRAPH_SIGN_STYLE, type ChangeKind } from './static-redline';
import { LAYOUT_NOTE_STYLE } from './same-words';


export interface CoverPageContent {
  originalName: string;
  modifiedName: string;
  /** Date and time of the comparison, already formatted for display. */
  comparedAt: string;
  insertions: number;
  deletions: number;
  moves: number;
  formattingChanges: number;
  /** Which uploads contained tracked changes of their own (compared as if accepted); undefined when neither did. */
  trackedChangesIn?: 'original' | 'modified' | 'both';
  /** Set when insertions are shown in the alternative colour, because a document itself uses blue double underline. */
  alternativeInsertionColor?: boolean;
  /** Deletions are shown in the alternative colour (a document itself contains red struck-through text). */
  alternativeDeletionColor?: boolean;
}

/** The legend's line for inserted text when insertions are not in the usual blue. */
export const DELETED_LEGEND_ALTERNATIVE = 'Deleted text (shown in dark orange, because this document itself contains red struck-through text)';
export const INSERTED_LEGEND_ALTERNATIVE = 'Inserted text (shown in magenta, because this document itself contains blue double-underlined text)';

/** Style ids of the cover page. The Checker recognises the cover page by these. */
export const COVER_STYLE = { title: 'RedlineCoverTitle', heading: 'RedlineCoverHeading', text: 'RedlineCoverText' } as const;

/** The legend's line for the note that shows a paragraph break which came or went (Stage 9): shaded, as the note is. */
/** The font of the paragraph break note: one every copy of Word has, so that the note is never set in a paragraph's symbol font. */
export const NOTE_FONT = 'Arial';
export const PARAGRAPH_SIGN_LEGEND = `${PARAGRAPH_SIGN} paragraph break or table row added or removed`;

export const LEGEND: Record<ChangeKind, string> = {
  inserted: 'Inserted text',
  deleted: 'Deleted text',
  movedFrom: 'Text moved from here',
  movedTo: 'Text moved to here',
};

const escapeXml = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function paragraph(style: string, text: string, runProperties = ''): string {
  return `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r>${runProperties}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r></w:p>`;
}

function changeRunProperties(kind: ChangeKind, alternativeInsertion: boolean, alternativeDeletion: boolean): string {
  const style =
    kind === 'inserted' && alternativeInsertion
      ? { ...CHANGE_STYLE.inserted, color: INSERTED_COLOR.alternative }
      : kind === 'deleted' && alternativeDeletion
        ? { ...CHANGE_STYLE.deleted, color: DELETED_COLOR.alternative }
        : CHANGE_STYLE[kind];
  const strike = style.strike === 'single' ? '<w:strike/>' : style.strike === 'double' ? '<w:dstrike/>' : '';
  const underline = style.underline ? `<w:u w:val="${style.underline}"/>` : '';
  return `<w:rPr>${strike}<w:color w:val="${style.color}"/>${underline}</w:rPr>`;
}

/** Said on the cover page when an upload came with tracked changes of its own: the reader must know what was compared. */
export const ACCEPTED_NOTE = {
  original: 'Note: the original contained tracked changes. It was compared as if they had all been accepted.',
  modified: 'Note: the modified document contained tracked changes. It was compared as if they had all been accepted.',
  both: 'Note: both documents contained tracked changes. They were compared as if those had all been accepted.',
} as const;

/** The lines of the cover page, in order. Exported so tests can state the expected wording once. */
export function coverLines(content: CoverPageContent): { style: string; text: string; kind?: ChangeKind; shaded?: boolean }[] {
  return [
    { style: COVER_STYLE.title, text: 'Comparison of documents' },
    { style: COVER_STYLE.text, text: `Original: ${content.originalName}` },
    { style: COVER_STYLE.text, text: `Modified: ${content.modifiedName}` },
    { style: COVER_STYLE.text, text: `Compared: ${content.comparedAt}` },
    ...(content.trackedChangesIn ? [{ style: COVER_STYLE.text, text: ACCEPTED_NOTE[content.trackedChangesIn] }] : []),
    { style: COVER_STYLE.heading, text: 'Legend' },
    ...(Object.keys(LEGEND) as ChangeKind[]).map((kind) => ({ style: COVER_STYLE.text, text: kind === 'inserted' && content.alternativeInsertionColor ? INSERTED_LEGEND_ALTERNATIVE : kind === 'deleted' && content.alternativeDeletionColor ? DELETED_LEGEND_ALTERNATIVE : LEGEND[kind], kind })),
    { style: COVER_STYLE.text, text: 'Text whose formatting changed', shaded: true },
    { style: COVER_STYLE.text, text: PARAGRAPH_SIGN_LEGEND, shaded: true },
    { style: COVER_STYLE.heading, text: 'Changes' },
    { style: COVER_STYLE.text, text: `Insertions: ${content.insertions}` },
    { style: COVER_STYLE.text, text: `Deletions: ${content.deletions}` },
    { style: COVER_STYLE.text, text: `Moves: ${content.moves}` },
    { style: COVER_STYLE.text, text: `Formatting changes: ${content.formattingChanges}` },
  ];
}

/**
 * The cover page as Word XML: its paragraphs, then an empty paragraph that ends
 * the cover's own section. `pageSetup` is the page size and margins XML copied
 * from the document's first section, so the cover matches the document's paper.
 */
export function coverPageXml(content: CoverPageContent, pageSetup: string): string {
  const body = coverLines(content)
    .map((line) => paragraph(line.style, line.text, line.kind ? changeRunProperties(line.kind, !!content.alternativeInsertionColor, !!content.alternativeDeletionColor) : line.shaded ? `<w:rPr><w:shd w:val="clear" w:color="auto" w:fill="${FORMAT_CHANGE_FILL}"/></w:rPr>` : ''))
    .join('');
  const sectionEnd = `<w:p><w:pPr><w:pStyle w:val="${COVER_STYLE.text}"/><w:sectPr>${pageSetup}</w:sectPr></w:pPr></w:p>`;
  return body + sectionEnd;
}

/** The cover page's paragraph styles, to be added to the document's styles part. */
export function coverStylesXml(basedOn: string | undefined): string {
  const base = basedOn ? `<w:basedOn w:val="${escapeXml(basedOn)}"/>` : '';
  const style = (id: string, name: string, pPr: string, rPr: string): string =>
    `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${name}"/>${base}<w:semiHidden/><w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`;
  // Each style states its own layout fully, so the cover looks the same whatever
  // the document's body style does. Properties are listed in schema order.
  const pPr = (before: number, after: number): string =>
    `<w:keepNext w:val="0"/><w:pageBreakBefore w:val="0"/><w:numPr><w:numId w:val="0"/></w:numPr><w:spacing w:before="${before}" w:after="${after}" w:line="240" w:lineRule="auto"/><w:ind w:left="0" w:right="0" w:firstLine="0"/><w:jc w:val="left"/>`;
  const rPr = (bold: boolean, size?: number): string =>
    `<w:b w:val="${bold ? 1 : 0}"/><w:i w:val="0"/><w:caps w:val="0"/><w:smallCaps w:val="0"/><w:strike w:val="0"/><w:dstrike w:val="0"/><w:vanish w:val="0"/><w:color w:val="000000"/>${size ? `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>` : ''}<w:u w:val="none"/>`;
  // The old clause number shown on a removed paragraph: a character style that changes nothing by itself.
  const oldNumber = `<w:style w:type="character" w:customStyle="1" w:styleId="${OLD_NUMBER_STYLE}"><w:name w:val="Redline Old Number"/><w:semiHidden/></w:style>`;
  // The note over wording whose layout changed (same-words.ts): small, kept with what follows, never numbered.
  const layoutNote = style(LAYOUT_NOTE_STYLE, 'Redline Layout Note', pPr(60, 60).replace('<w:keepNext w:val="0"/>', '<w:keepNext/>'), rPr(false, 18));
  // The note's style states its whole look, so that nothing of the paragraph it stands in can reach it: a plain
  // font (never the paragraph's symbol font), black, 9 point, upright, no underline, strike, border or
  // effect, not hidden, not squeezed or raised. The Checker verifies that the style states each of these.
  const off = (...names: string[]): string => names.map((name) => `<w:${name} w:val="0"/>`).join('');
  const NOTE_LOOK =
    `<w:rFonts w:ascii="${NOTE_FONT}" w:hAnsi="${NOTE_FONT}" w:eastAsia="${NOTE_FONT}" w:cs="${NOTE_FONT}"/>` +
    off('b', 'i', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'vanish', 'webHidden') +
    '<w:color w:val="000000"/><w:spacing w:val="0"/><w:w w:val="100"/><w:position w:val="0"/><w:sz w:val="18"/><w:szCs w:val="18"/>' +
    '<w:u w:val="none"/><w:effect w:val="none"/><w:bdr w:val="nil"/><w:vertAlign w:val="baseline"/><w:em w:val="none"/><w:specVanish w:val="0"/>';
  // The note at the end of a paragraph whose mark came or went: small, plain and black whatever the paragraph's
  // own style says (a heading in capitals, white type on a dark table row, a style of hidden drafting notes).
  const paragraphSign = `<w:style w:type="character" w:customStyle="1" w:styleId="${PARAGRAPH_SIGN_STYLE}"><w:name w:val="Redline Paragraph Sign"/><w:semiHidden/><w:rPr>${NOTE_LOOK}</w:rPr></w:style>`;
  return (
    oldNumber +
    paragraphSign +
    layoutNote +
    style(COVER_STYLE.title, 'Redline Cover Title', pPr(0, 360), rPr(true, 36)) +
    style(COVER_STYLE.heading, 'Redline Cover Heading', pPr(360, 120), rPr(true)) +
    style(COVER_STYLE.text, 'Redline Cover Text', pPr(0, 80), rPr(false))
  );
}
