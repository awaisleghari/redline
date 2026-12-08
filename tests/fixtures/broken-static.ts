/**
 * Deliberately broken static redlines ("checking the Checker", Stage 3).
 * Each takes the genuine static redline of a generated pair and damages it in
 * one way. `caughtBy` lists the checks that catch the damage directly;
 * `expectedStaticFailures` adds the checks that cannot run once a text check
 * has failed.
 */
import type { CheckId } from '../../src/checker';
import type { ZipEntries } from '../../src/common/zip';

export interface BrokenStaticCase {
  id: string;
  description: string;
  pairId: string;
  damage: (files: ZipEntries) => void;
  caughtBy: CheckId[];
}

const decoder = new TextDecoder();
const encoder = new TextEncoder();
const DOC = 'word/document.xml';

function edit(files: ZipEntries, part: string, change: (xml: string) => string): void {
  const bytes = files.get(part);
  if (!bytes) throw new Error(`broken case: part ${part} not found`);
  const before = decoder.decode(bytes);
  const after = change(before);
  if (after === before) throw new Error(`broken case: the edit to ${part} changed nothing`);
  files.set(part, encoder.encode(after));
}

function swap(xml: string, from: string | RegExp, to: string): string {
  const matches = typeof from === 'string' ? xml.split(from).length - 1 : (xml.match(new RegExp(from.source, 'g')) ?? []).length;
  if (matches !== 1) throw new Error(`broken case: expected exactly one match for ${String(from)}, found ${matches}`);
  return xml.replace(from, to);
}

const DEL = '<w:rPr><w:strike/><w:color w:val="FF0000"/></w:rPr>';
const INS = '<w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr>';
const SHADE = '<w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/>';
/** The note the Producer writes at a paragraph break that came or went with no word changed: its style, the shading, and what it says. */
const NOTE_LOOK = `<w:rPr><w:rStyle w:val="RedlineParagraphSign"/><w:highlight w:val="none"/>${SHADE}</w:rPr>`;
const note = (says: string, look = NOTE_LOOK): string => `<w:r>${look}<w:t xml:space="preserve">${says}</w:t></w:r>`;
const NOTE_ADDED = note('¶ break added');
const NOTE_REMOVED = note('¶ break removed');
const ROW_ADDED = note('¶ table row added');
/** An empty paragraph whose mark is left plain, as the Producer leaves each cell of a row that carries a row note. */
const PLAIN_EMPTY = '<w:p><w:pPr><w:rPr/></w:pPr></w:p>';
const NOTE_STYLE = /<w:style\b[^>]*w:styleId="RedlineParagraphSign"[^>]*>.*?<\/w:style>/s;
/** Change one thing inside the note's style. */
const inNoteStyle = (xml: string, from: string | RegExp, to: string): string => xml.replace(NOTE_STYLE, (style) => swap(style, from, to));

export const BROKEN_STATIC_CASES: BrokenStaticCase[] = [
  // ----- check 3: the two documents must be recoverable from the formatting -----
  {
    id: 'static-dropped-word',
    description: 'A word of unchanged text is missing.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, ' skill and care.', ' and care.')),
    caughtBy: ['static-new', 'static-old'],
  },
  {
    id: 'static-deletion-styled-as-insertion',
    description: 'Deleted text is formatted as an insertion.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${DEL}<w:t>reasonable</w:t></w:r>`, `<w:r>${INS}<w:t>reasonable</w:t></w:r>`)),
    caughtBy: ['static-new', 'static-old', 'cover-page'],
  },
  {
    id: 'static-deletion-not-struck',
    description: 'Deleted text is red but not struck through, so it reads as ordinary text.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${DEL}<w:t>reasonable</w:t></w:r>`, '<w:r><w:rPr><w:color w:val="FF0000"/></w:rPr><w:t>reasonable</w:t></w:r>')),
    caughtBy: ['static-new', 'cover-page'],
  },
  {
    id: 'static-insertion-wrong-colour',
    description: 'Inserted text is double underlined but not in the insertion colour.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${INS}<w:t>exceptional</w:t></w:r>`, '<w:r><w:rPr><w:color w:val="1F3864"/><w:u w:val="double"/></w:rPr><w:t>exceptional</w:t></w:r>')),
    caughtBy: ['static-old', 'formatting', 'cover-page'],
  },
  {
    id: 'static-insertion-unmarked',
    description: 'Inserted text carries no marking at all.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${INS}<w:t>exceptional</w:t></w:r>`, '<w:r><w:t>exceptional</w:t></w:r>')),
    caughtBy: ['static-old', 'cover-page'],
  },
  {
    id: 'static-wrong-digit-in-insertion',
    description: 'The inserted amount is wrong ($30,000 shown as $80,000).',
    pairId: 'number-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:t>$30,000</w:t>', '<w:t>$80,000</w:t>')),
    caughtBy: ['static-new'],
  },
  {
    id: 'static-deleted-paragraph-mark-unmarked',
    description: "A deleted paragraph's text is struck but the paragraph itself is not marked as deleted.",
    pairId: 'deleted-paragraph',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr>${DEL}</w:pPr>`, '<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr>')),
    // (The count of deletions is unaffected: the struck text is still one unbroken deletion.)
    caughtBy: ['static-new'],
  },
  {
    id: 'static-move-shown-as-deletion',
    description: 'A moved-from clause is formatted as a plain deletion.',
    pairId: 'moved-paragraph',
    damage: (f) => edit(f, DOC, (x) => x.replaceAll('<w:rPr><w:dstrike/><w:color w:val="008000"/></w:rPr>', DEL)),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-header-altered',
    description: 'Unchanged header text is different.',
    pairId: 'header-change',
    damage: (f) => edit(f, 'word/header1.xml', (x) => swap(x, ' - Confidential', ' - Public')),
    caughtBy: ['static-new', 'static-old'],
  },
  {
    id: 'static-deleted-row-left-standing',
    description: "A deleted table row's cells are not all marked as deleted, so an empty row would survive.",
    pairId: 'table-row-deleted',
    damage: (f) =>
      edit(f, DOC, (x) => {
        const marks = [...x.matchAll(/<w:tc><w:p><w:pPr>(<w:numPr><w:numId w:val="0"\/><\/w:numPr>)?<w:rPr><w:strike\/><w:color w:val="FF0000"\/><\/w:rPr><\/w:pPr>/g)];
        if (marks.length !== 2) throw new Error(`broken case: expected 2 deleted cells, found ${marks.length}`);
        const last = marks[1]!;
        return x.slice(0, last.index) + '<w:tc><w:p><w:pPr></w:pPr>' + x.slice(last.index + last[0].length);
      }),
    caughtBy: ['static-new'],
  },
  // ----- check 4: no tracked changes may remain -----
  {
    id: 'static-leftover-tracked-change',
    description: 'A tracked insertion is still in the file.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${INS}<w:t>exceptional</w:t></w:r>`, `<w:ins w:id="900" w:author="x" w:date="2026-01-01T00:00:00Z"><w:r>${INS}<w:t>exceptional</w:t></w:r></w:ins>`)),
    caughtBy: ['no-tracked-changes'],
  },
  {
    id: 'static-leftover-formatting-record',
    description: 'A tracked formatting-change record is still in the file.',
    pairId: 'one-word-change',
    damage: (f) =>
      edit(f, DOC, (x) => swap(x, `${INS}<w:t>exceptional`, `${INS.replace('</w:rPr>', '<w:rPrChange w:id="901" w:author="x" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr>')}<w:t>exceptional`)),
    caughtBy: ['no-tracked-changes'],
  },
  {
    id: 'static-leftover-move-marker',
    description: 'A move range marker is still in the file.',
    pairId: 'moved-paragraph',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(x, '<w:p><w:r><w:t xml:space="preserve">This Agreement is governed', '<w:p><w:moveFromRangeEnd w:id="5"/><w:r><w:t xml:space="preserve">This Agreement is governed'),
      ),
    caughtBy: ['no-tracked-changes', 'structure'],
  },
  // ----- check 5: the cover page -----
  {
    id: 'static-wrong-cover-count',
    description: 'The cover page claims two insertions where there is one.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, 'Insertions: 1<', 'Insertions: 2<')),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-wrong-cover-file-name',
    description: 'The cover page names a different file.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, 'Modified: modified.docx<', 'Modified: other.docx<')),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-cover-page-missing',
    description: 'The cover page is missing.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => x.replace(/<w:body>.*?<w:sectPr>.*?<\/w:sectPr><\/w:pPr><\/w:p>/, '<w:body>')),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-text-hidden-in-cover-style',
    description: 'A sentence of the document was given the cover-page style, which would exempt it from the text checks.',
    pairId: 'one-word-change',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(
          x,
          '<w:p><w:r><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r></w:p>',
          '<w:p><w:pPr><w:pStyle w:val="RedlineCoverText"/></w:pPr><w:r><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r></w:p>',
        ),
      ),
    caughtBy: ['completeness'],
  },
  // ----- found by the Stage 3 independent review: each of these once passed -----
  {
    id: 'static-deletion-shown-as-move-with-cover-adjusted',
    description: 'A deletion is formatted as moved-from text and the cover page is altered to agree, though nothing arrives anywhere.',
    pairId: 'one-word-change',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(swap(swap(x, `<w:r>${DEL}<w:t>reasonable</w:t></w:r>`, '<w:r><w:rPr><w:dstrike/><w:color w:val="008000"/></w:rPr><w:t>reasonable</w:t></w:r>'), 'Deletions: 1<', 'Deletions: 0<'), 'Moves: 0<', 'Moves: 1<'),
      ),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-legend-sample-in-wrong-style',
    description: 'The legend shows "Inserted text" in the deletion style.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `${INS}<w:t xml:space="preserve">Inserted text`, `${DEL}<w:t xml:space="preserve">Inserted text`)),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-cover-count-hidden',
    description: 'A count on the cover page is formatted as hidden text.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:r><w:t xml:space="preserve">Deletions: 1</w:t>', '<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">Deletions: 1</w:t>')),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-cover-style-on-a-changed-table-cell',
    description: 'A changed paragraph inside a table is given the cover-page style, which would hide it from the counts.',
    pairId: 'table-cell-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:tc><w:p><w:r><w:t xml:space="preserve">USD </w:t>', '<w:tc><w:p><w:pPr><w:pStyle w:val="RedlineCoverText"/></w:pPr><w:r><w:t xml:space="preserve">USD </w:t>')),
    // Refused outright, and the counts no longer agree either (cover-styled paragraphs are not counted).
    caughtBy: ['completeness', 'cover-page'],
  },
  {
    id: 'static-text-inside-deleted-box-unmarked',
    description: 'Text inside a deleted text box is not itself marked as deleted.',
    pairId: 'text-box-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${DEL}<w:t xml:space="preserve">Director</w:t></w:r>`, '<w:r><w:t xml:space="preserve">Director</w:t></w:r>')),
    caughtBy: ['completeness', 'cover-page'],
  },
  {
    id: 'static-insertion-also-struck',
    description: 'Inserted text is also struck through, so it reads as deleted.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${INS}<w:t>exceptional</w:t></w:r>`, '<w:r><w:rPr><w:strike/><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr><w:t>exceptional</w:t></w:r>')),
    caughtBy: ['formatting'],
  },
  {
    id: 'static-unchanged-text-struck',
    description: 'An unchanged sentence is struck through in black.',
    pairId: 'one-word-change',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(
          x,
          '<w:p><w:r><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r></w:p>',
          '<w:p><w:r><w:rPr><w:strike/></w:rPr><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r></w:p>',
        ),
      ),
    caughtBy: ['formatting', 'format-marks'],
  },
  {
    id: 'static-theme-colour-over-deletion-red',
    description: 'Deleted text carries a theme colour that Word shows in place of red.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r>${DEL}<w:t>reasonable</w:t></w:r>`, '<w:r><w:rPr><w:strike/><w:color w:val="FF0000" w:themeColor="text1"/></w:rPr><w:t>reasonable</w:t></w:r>')),
    // It reads as ordinary struck-through text: wrong on the modified side, and unmarked strikethrough on the original side.
    caughtBy: ['static-new', 'cover-page', 'format-marks'],
  },
  {
    id: 'static-old-number-hidden',
    description: "A deleted clause's old number is formatted as hidden text.",
    pairId: 'numbered-clause-deleted',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:rStyle w:val="RedlineOldNumber"/><w:strike/>', '<w:rStyle w:val="RedlineOldNumber"/><w:strike/><w:vanish/>')),
    caughtBy: ['completeness'],
  },
  // ----- check 8 and formatting marks -----
  {
    id: 'static-bold-lost',
    description: 'Unchanged bold text is no longer bold.',
    pairId: 'formatted-text-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:r><w:rPr><w:b\/><w:bCs\/><\/w:rPr>(<w:t[^>]*>Services<\/w:t>)<\/w:r>/, '<w:r>$1</w:r>')),
    caughtBy: ['formatting', 'format-marks'],
  },
  {
    id: 'static-text-hidden',
    description: 'An unchanged sentence was made hidden text.',
    pairId: 'one-word-change',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(
          x,
          '<w:p><w:r><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r></w:p>',
          '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r></w:p>',
        ),
      ),
    caughtBy: ['formatting', 'format-marks'],
  },
  {
    id: 'static-format-change-not-shaded',
    description: 'Text that became bold is not marked as a formatting change.',
    pairId: 'formatting-only-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:rPr><w:b/><w:bCs/>${SHADE}</w:rPr>`, '<w:rPr><w:b/><w:bCs/></w:rPr>')),
    caughtBy: ['format-marks', 'cover-page'],
  },
  {
    id: 'static-shaded-without-format-change',
    description: 'Text whose formatting did not change is marked as a formatting change.',
    pairId: 'formatting-only-change',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(
          x,
          '<w:r><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r>',
          `<w:r><w:rPr>${SHADE}</w:rPr><w:t xml:space="preserve">This Agreement is governed by the laws of England and Wales.</w:t></w:r>`,
        ),
      ),
    caughtBy: ['format-marks', 'cover-page'],
  },
  // ----- clause numbers -----
  {
    id: 'static-old-number-wrong',
    description: 'A deleted clause shows the wrong old number.',
    pairId: 'numbered-clause-deleted',
    damage: (f) => edit(f, DOC, (x) => swap(x, '>(b)</w:t><w:tab/>', '>(d)</w:t><w:tab/>')),
    caughtBy: ['numbering'],
  },
  {
    id: 'static-old-number-missing',
    description: 'A deleted clause does not show its old number.',
    pairId: 'numbered-clause-deleted',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:r><w:rPr><w:rStyle w:val="RedlineOldNumber"\/>.*?<\/w:r>/, '')),
    caughtBy: ['numbering'],
  },
  {
    id: 'static-deleted-clause-still-numbered',
    description: 'A deleted clause keeps its automatic number, so every later clause is numbered one too high.',
    pairId: 'numbered-clause-deleted',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:numPr><w:numId w:val="0"/></w:numPr>', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>')),
    caughtBy: ['numbering'],
  },
  {
    id: 'static-clause-unnumbered',
    description: 'A surviving clause lost its automatic number.',
    pairId: 'numbered-list-change',
    damage: (f) => edit(f, DOC, (x) => x.replace('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>', '')),
    caughtBy: ['numbering'],
  },
  // ----- the redline's own styles -----
  {
    id: 'static-cover-styles-undefined',
    description: 'The cover page\'s styles are not in the document\'s style sheet (found on a real contract: they had been written into the style sheet of the template\'s glossary instead), so Word shows the cover page with none of its layout.',
    pairId: 'numbered-clause-deleted',
    damage: (f) => edit(f, 'word/styles.xml', (x) => x.replace(/<w:style\b[^>]*w:styleId="RedlineCover\w*"[^>]*>.*?<\/w:style>/gs, '')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-old-number-style-undefined',
    description: 'The style of the old clause numbers is not in the document\'s style sheet.',
    pairId: 'numbered-clause-deleted',
    damage: (f) => edit(f, 'word/styles.xml', (x) => swap(x, /<w:style\b[^>]*w:styleId="RedlineOldNumber"[^>]*>.*?<\/w:style>/s, '')),
    caughtBy: ['completeness'],
  },
  // ----- links on unchanged words (shown by shading: owner's decision, 2026-11-27) -----
  {
    id: 'static-new-link-not-shaded',
    description: 'A word that became a link is shown in its new link with no shading, so nothing tells the reader that it changed.',
    pairId: 'link-added-to-word',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:rPr>${SHADE}</w:rPr><w:t>Client</w:t>`, '<w:t>Client</w:t>')),
    caughtBy: ['format-marks', 'cover-page'],
  },
  {
    id: 'static-lost-link-not-shaded',
    description: 'A word that stopped being a link is shown as plain text with no shading.',
    pairId: 'link-removed-from-word',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:rPr>${SHADE}</w:rPr><w:t>Client</w:t>`, '<w:t>Client</w:t>')),
    caughtBy: ['format-marks', 'cover-page'],
  },
  {
    id: 'static-deleted-text-given-a-link',
    description: 'A deleted word is shown inside a link it never had in the original document.',
    pairId: 'link-removed-from-word',
    damage: (f) => edit(f, DOC, (x) => swap(x, /(<w:r><w:rPr><w:strike\/><w:color w:val="FF0000"\/><\/w:rPr><w:t[^>]*>Fees<\/w:t><\/w:r>)/, '<w:hyperlink w:anchor="_Elsewhere">$1</w:hyperlink>')),
    caughtBy: ['format-marks'],
  },
  {
    id: 'static-shading-beside-a-changed-link',
    description: 'In a document where a link changed, other text that did not change at all is shaded too.',
    pairId: 'link-removed-from-word',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:r><w:t xml:space="preserve">This Services Agreement/, `<w:r><w:rPr>${SHADE}</w:rPr><w:t xml:space="preserve">This Services Agreement`)),
    caughtBy: ['format-marks', 'cover-page'],
  },
  // ----- layout notes: unchanged wording whose container changed (owner's decision, 2026-11-27) -----
  {
    id: 'static-layout-note-covers-too-little',
    description: 'A layout note claims fewer paragraphs than the table it replaces held.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, DOC, (x) => swap(x, 'the next 4 paragraphs were', 'the next 3 paragraphs were')),
    caughtBy: ['static-old'],
  },
  {
    id: 'static-layout-note-wrong-count-of-old-paragraphs',
    description: 'A layout note says the table was five paragraphs before; the original has four there.',
    pairId: 'list-became-table',
    damage: (f) => edit(f, DOC, (x) => swap(x, 'previously 4 separate paragraphs', 'previously 5 separate paragraphs')),
    caughtBy: ['static-old'],
  },
  {
    id: 'static-layout-note-missing',
    description: 'The list is shown unmarked where the original had a table, with no note at all.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:p><w:pPr><w:pStyle w:val="RedlineLayoutNote"\/><\/w:pPr>.*?<\/w:p>/, '')),
    caughtBy: ['static-old', 'cover-page'],
  },
  {
    id: 'static-layout-note-not-shaded',
    description: 'A layout note is printed as ordinary text, so it reads as part of the contract.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:rPr>${SHADE}</w:rPr><w:t xml:space="preserve">Layout changed`, '<w:t xml:space="preserve">Layout changed')),
    caughtBy: ['completeness', 'cover-page'],
  },
  {
    id: 'static-layout-note-hidden',
    description: 'A layout note is formatted as hidden text, so the reader is never told.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:rPr>${SHADE}</w:rPr><w:t xml:space="preserve">Layout changed`, `<w:rPr><w:vanish/>${SHADE}</w:rPr><w:t xml:space="preserve">Layout changed`)),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-layout-note-reworded',
    description: 'A layout note no longer says how much it covers.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, DOC, (x) => swap(x, 'Layout changed: the next 4 paragraphs were previously in a table.', 'Layout changed.')),
    caughtBy: ['completeness', 'static-old'],
  },
  {
    id: 'static-layout-note-style-undefined',
    description: 'The style of the layout notes is not in the document\'s style sheet.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, 'word/styles.xml', (x) => swap(x, /<w:style\b[^>]*w:styleId="RedlineLayoutNote"[^>]*>.*?<\/w:style>/s, '')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-layout-note-over-marked-text',
    description: 'A line under a layout note (which says only the layout changed) is marked as inserted.',
    pairId: 'table-became-list',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:r><w:t xml:space="preserve">Credit card<\/w:t><\/w:r>/, `<w:r>${INS}<w:t xml:space="preserve">Credit card</w:t></w:r>`)),
    caughtBy: ['static-old', 'cover-page'],
  },
  // ----- the package -----
  {
    id: 'static-broken-comment-anchor',
    description: 'A comment has a start marker but no end marker.',
    pairId: 'comment-kept',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:commentRangeEnd w:id="0" ?\/>/, '')),
    caughtBy: ['structure'],
  },
  // ----- Stage 9 (revised): the note at a paragraph break that came or went with no word changed -----
  {
    id: 'static-break-note-missing',
    description: 'A clause was divided in two with no word changed, and no note says so: nothing at all is printed for the change.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, '')),
    caughtBy: ['static-old', 'cover-page'],
  },
  {
    id: 'static-break-note-missing-where-clauses-were-joined',
    description: 'Two clauses were joined into one with no word changed, and no note says so.',
    pairId: 'paragraphs-joined',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_REMOVED, '')),
    caughtBy: ['static-new', 'cover-page'],
  },
  {
    id: 'static-break-mark-coloured-and-no-note',
    description: 'A paragraph break that was added is shown only by formatting the paragraph mark as an insertion, which prints nothing: no note, and no inserted word beside it.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:pPr><w:rPr/></w:pPr><w:r><w:t>The Supplier shall provide the Services with reasonable skill and care.</w:t></w:r>${NOTE_ADDED}`, `<w:pPr>${INS}</w:pPr><w:r><w:t>The Supplier shall provide the Services with reasonable skill and care.</w:t></w:r>`)),
    caughtBy: ['static-old', 'completeness', 'cover-page'] // (the old wording also loses the space the note stood for),
  },
  {
    id: 'static-empty-paragraph-coloured-and-no-note',
    description: 'An empty paragraph that was added is shown only by formatting its paragraph mark as an insertion: both wordings can be read from the redline, and nothing is printed.',
    pairId: 'empty-paragraph-added',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:p><w:pPr><w:rPr/></w:pPr>${NOTE_ADDED}</w:p>`, `<w:p><w:pPr>${INS}</w:pPr></w:p>`)),
    caughtBy: ['completeness', 'cover-page'],
  },
  {
    id: 'static-break-note-on-unchanged-mark',
    description: 'A note says a paragraph break was added at the end of a paragraph whose mark did not change.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, ' skill and care.</w:t></w:r>', ` skill and care.</w:t></w:r>${NOTE_ADDED}`)),
    caughtBy: ['static-old', 'cover-page'],
  },
  {
    id: 'static-break-note-wrong-kind',
    description: 'A paragraph break that was added carries the note of one that was removed.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, NOTE_REMOVED)),
    caughtBy: ['static-new', 'static-old'],
  },
  {
    id: 'static-break-note-at-coloured-mark',
    description: 'A note stands at a paragraph mark that is also formatted as a deletion: the two say different things about one paragraph break.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:pPr><w:rPr/></w:pPr><w:r><w:t>The Supplier shall provide', `<w:pPr>${DEL}</w:pPr><w:r><w:t>The Supplier shall provide`)),
    caughtBy: ['static-new', 'static-old', 'completeness', 'cover-page'],
  },
  {
    id: 'static-break-note-not-shaded',
    description: 'A note is printed as ordinary text, without the shading that marks it as a note of the comparison.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', '<w:rPr><w:rStyle w:val="RedlineParagraphSign"/><w:highlight w:val="none"/></w:rPr>'))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-formatted-as-an-insertion',
    description: 'A note is coloured and underlined as an insertion, so it reads as words added to the contract.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('</w:rPr>', '<w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr>')))),
    caughtBy: ['completeness', 'cover-page'] // (the Checker's own count sees a coloured note as an insertion),
  },
  {
    id: 'static-break-note-carries-words',
    description: 'Words are typed into a note, where the comparison of the text would not see them.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added. The Customer waives all claims.'))),
    caughtBy: ['static-old', 'completeness'] // (a note that is not a proper note says nothing about its paragraph mark),
  },
  {
    id: 'static-break-note-carries-a-second-text',
    description: 'A note holds what a note says and then more text in a second piece.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, NOTE_ADDED.replace('</w:t>', '</w:t><w:t xml:space="preserve"> The Customer waives all claims.</w:t>'))),
    caughtBy: ['static-old', 'completeness'] // (a note that is not a proper note says nothing about its paragraph mark),
  },
  {
    id: 'static-break-note-hidden',
    description: 'A note is formatted as hidden text, so it is not printed.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('</w:rPr>', '<w:vanish/></w:rPr>')))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-hidden-by-its-style',
    description: "The note's style makes it hidden text, so no note is printed.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:vanish w:val="0"/>', '<w:vanish/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-too-small',
    description: "The note's style sets it in 1 point, too small to be read.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:sz w:val="18"/>', '<w:sz w:val="2"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-not-last',
    description: 'A note stands in the middle of its paragraph, not at the paragraph mark.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, `<w:r><w:t>The Supplier shall provide the Services with reasonable skill and care.</w:t></w:r>${NOTE_ADDED}`, `${NOTE_ADDED}<w:r><w:t>The Supplier shall provide the Services with reasonable skill and care.</w:t></w:r>`)),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-twice',
    description: 'A paragraph carries two notes.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, NOTE_ADDED + NOTE_ADDED)),
    caughtBy: ['static-old', 'completeness', 'cover-page'] // (a note that is not a proper note says nothing about its paragraph mark; and each note is counted),
  },
  {
    id: 'static-break-note-in-the-colour-of-its-shading',
    description: "The note's style sets its words in the cream of its own shading, so the note cannot be seen.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:color w:val="000000"/>', '<w:color w:val="FFF2CC"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-dressed-as-an-insertion-by-its-style',
    description: "The note's style sets it in blue with a double underline, so it reads as words added to the contract.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:color w:val="000000"/><w:spacing w:val="0"/>', '<w:color w:val="0000FF"/><w:spacing w:val="0"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-underlined-by-its-style',
    description: "The note's style underlines it twice, the mark of an insertion.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:u w:val="none"/>', '<w:u w:val="double"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-in-a-symbol-font',
    description: "The note's style sets it in a font of signs, so its words print as symbols.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, /<w:rFonts [^>]*\/>/, '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-font-left-to-the-paragraph',
    description: "The note's style names no font, so a heading set in a font of signs would print the note as symbols.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, /<w:rFonts [^>]*\/>/, '')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-colour-left-to-the-paragraph',
    description: "The note's style names no colour, so a paragraph of white type would print the note in white.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:color w:val="000000"/>', '')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-highlighted-black',
    description: 'A note is highlighted in black, so it is blacked out.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('<w:highlight w:val="none"/>', '<w:highlight w:val="black"/>')))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-highlight-not-ruled-out',
    description: 'A note does not say that it is not highlighted, so highlighting that reaches it from the paragraph would black it out.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('<w:highlight w:val="none"/>', '')))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-struck-by-its-style',
    description: "The note's style strikes it through, the mark of a deletion.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:strike w:val="0"/>', '<w:strike/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-squeezed-to-nothing',
    description: "The note's style squeezes its letters to a hundredth of their width.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:w w:val="100"/>', '<w:w w:val="1"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-blacked-out-by-a-pattern',
    description: 'The shading of a note is a solid black pattern over its cream fill, so the note is blacked out.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('w:val="clear" w:color="auto"', 'w:val="solid" w:color="000000"')))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-claims-a-move',
    description: 'A paragraph break that was added is said to have been moved here: nothing in the documents moved.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ paragraph break moved to here'))),
    caughtBy: ['static-old', 'completeness'], // (no note says that: the words are read as words of the contract)
  },
  {
    id: 'static-break-note-a-second-colour-in-its-style',
    description: "The note's style states its black colour and then a second colour, the cream of its shading: a program that takes the last one prints the note unseen.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:color w:val="000000"/>', '<w:color w:val="000000"/><w:color w:val="FFF2CC"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-a-second-size-in-its-style',
    description: "The note's style states its size and then a second one, of one point.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:sz w:val="18"/>', '<w:sz w:val="18"/><w:sz w:val="2"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-right-to-left-by-its-style',
    description: "The note's style marks it as right-to-left, complex-script type, which Word's file format lets no style do.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:vertAlign w:val="baseline"/>', '<w:vertAlign w:val="baseline"/><w:rtl/><w:cs/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-tiny-as-complex-script',
    description: "The note's style sets its size for complex-script type to one point.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:szCs w:val="18"/>', '<w:szCs w:val="2"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-fitted-to-no-width',
    description: "The note's style fits its text into a width of one point.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:vertAlign w:val="baseline"/>', '<w:fitText w:val="20" w:id="1"/><w:vertAlign w:val="baseline"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-based-on-another-style',
    description: "The note's style is based on another style, from which it could take anything it does not state.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:semiHidden/>', '<w:basedOn w:val="RedlineCoverText"/><w:semiHidden/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-filled-with-nothing',
    description: "The note's style gives its letters no fill, by an extension of the file format, so they are not printed.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '</w:rPr>', '<w14:textFill xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:noFill/></w14:textFill></w:rPr>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-style-of-the-wrong-kind',
    description: "The note's style is defined as a paragraph style, so it does not apply to the note's run at all.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, 'w:type="character"', 'w:type="paragraph"')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-with-a-second-style',
    description: 'A note names a second character style after its own, one of hidden white type.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('<w:highlight', '<w:rStyle w:val="RedlineOldNumber"/><w:highlight')))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-shaded-in-a-theme-colour',
    description: "A note's shading names a theme colour beside its cream fill: the dark text colour of the theme, under black words.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, note('¶ break added', NOTE_LOOK.replace('w:fill="FFF2CC"', 'w:fill="FFF2CC" w:themeFill="text1"')))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-style-defined-twice',
    description: "The note's style is defined twice, first as hidden text and then as it should be: a program that takes the first definition prints no note.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => x.replace(NOTE_STYLE, (style) => style.replace('<w:vanish w:val="0"/>', '<w:vanish/>') + style)),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-style-name-shared',
    description: "A second style, of hidden text, carries the name of the note's style: a program that finds styles by name may take it for the note's.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => x.replace(NOTE_STYLE, (style) => style + style.replace('w:styleId="RedlineParagraphSign"', 'w:styleId="RedlineOther"').replace('<w:vanish w:val="0"/>', '<w:vanish/>'))),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-huge',
    description: "The note's style sets it in type of 1,600 points, which no page shows.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, '<w:sz w:val="18"/>', '<w:sz w:val="3200"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-in-an-unknown-font',
    description: "The note's style sets it in a font that is not a known font of letters (one of pictures, whose name does not say so).",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => inNoteStyle(x, /<w:rFonts [^>]*\/>/, '<w:rFonts w:ascii="MS Outlook" w:hAnsi="MS Outlook" w:eastAsia="MS Outlook" w:cs="MS Outlook"/>')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-in-a-link',
    description: 'A note stands inside a link, not directly at the end of its paragraph.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, `<w:hyperlink w:anchor="nowhere">${NOTE_ADDED}</w:hyperlink>`)),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-style-missing',
    description: "The style of the note is not in the document's style sheet.",
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, 'word/styles.xml', (x) => swap(x, NOTE_STYLE, '')),
    caughtBy: ['completeness'],
  },
  {
    id: 'static-break-note-legend-missing',
    description: 'The cover page does not explain the note.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:p><w:pPr><w:pStyle w:val="RedlineCoverText"\/><\/w:pPr><w:r><w:rPr><w:shd [^>]*\/><\/w:rPr><w:t xml:space="preserve">¶ paragraph break or table row changed<\/w:t><\/w:r><\/w:p>/, '')),
    caughtBy: ['cover-page'],
  },
  {
    id: 'static-break-note-hides-a-dropped-word',
    description: 'Where a clause was divided the space between its halves is left out, the note standing for it; here the first word after the break is left out as well.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, '<w:t>The Customer shall pay the Fees', '<w:t>Customer shall pay the Fees')),
    caughtBy: ['static-new', 'static-old'],
  },
  {
    id: 'static-break-note-hides-a-dropped-full-stop',
    description: 'Where a clause was divided the space between its halves is left out; here the full stop before the break is left out as well.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, `skill and care.</w:t></w:r>${NOTE_ADDED}`, `skill and care</w:t></w:r>${NOTE_ADDED}`)),
    caughtBy: ['static-new', 'static-old'],
  },
  {
    id: 'static-break-note-invents-a-break',
    description: 'A note says a paragraph break was removed in the middle of a clause that was never divided; in the modified wording the two halves then run together with no space between them.',
    pairId: 'one-word-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, /<w:t xml:space="preserve">This Agreement is governed by<\/w:t>|<w:t( xml:space="preserve")?>This Agreement is governed by the laws of England and Wales\.<\/w:t>/, `<w:t xml:space="preserve">This Agreement is governed by</w:t></w:r>${NOTE_REMOVED}</w:p><w:p><w:r><w:t xml:space="preserve">the laws of England and Wales.</w:t>`)),
    caughtBy: ['static-old', 'cover-page'],
  },
  // ----- the note of a table row that came or went and holds no words -----
  {
    id: 'static-row-note-missing',
    description: 'An empty row was added to a table, and no note says so: nothing at all is printed for the change.',
    pairId: 'empty-table-row-added',
    damage: (f) => edit(f, DOC, (x) => swap(x, ROW_ADDED, '')),
    caughtBy: ['static-old', 'cover-page'],
  },
  {
    id: 'static-row-note-wrong-kind',
    description: 'A table row that was added carries the note of one that was removed.',
    pairId: 'empty-table-row-added',
    damage: (f) => edit(f, DOC, (x) => swap(x, ROW_ADDED, note('¶ table row removed'))),
    caughtBy: ['static-new', 'static-old'],
  },
  {
    id: 'static-row-note-in-second-cell',
    description: 'The note of a table row stands in its second cell, not its first.',
    pairId: 'empty-table-row-added',
    damage: (f) =>
      edit(f, DOC, (x) => {
        const without = swap(x, ROW_ADDED, '');
        if (without.split(PLAIN_EMPTY).length - 1 !== 2) throw new Error('broken case: expected the two empty cells of the added row');
        const second = without.lastIndexOf(PLAIN_EMPTY);
        return without.slice(0, second) + PLAIN_EMPTY.replace('</w:p>', `${ROW_ADDED}</w:p>`) + without.slice(second + PLAIN_EMPTY.length);
      }),
    caughtBy: ['static-old', 'completeness'],
  },
  {
    id: 'static-row-note-outside-a-table',
    description: 'The note of a table row stands at the end of an ordinary paragraph.',
    pairId: 'paragraph-divided',
    damage: (f) => edit(f, DOC, (x) => swap(x, NOTE_ADDED, ROW_ADDED)),
    caughtBy: ['static-old', 'completeness'],
  },
  {
    id: 'static-row-note-on-a-row-that-stayed',
    description: 'A note says a table row was removed, on a row of words that is in both documents: read at its word, the modified table would lose the row.',
    pairId: 'table-cell-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, /(<w:t xml:space="preserve">Hosting<\/w:t><\/w:r>)(<\/w:p><\/w:tc>)/, `$1${note('¶ table row removed')}$2`)),
    caughtBy: ['completeness', 'cover-page'], // (the text reads the same with the note or without: what is wrong is what the note says)
  },
  {
    id: 'static-break-note-before-a-table',
    description: 'A note says a paragraph break was removed at the end of a paragraph that a table follows, where no break can be removed.',
    pairId: 'table-cell-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, /(<\/w:r>)(<\/w:p><w:tbl>)/, `$1${NOTE_REMOVED}$2`)),
    caughtBy: ['completeness', 'cover-page'],
  },
  {
    id: 'static-break-note-at-the-end-of-a-cell',
    description: 'A note says a paragraph break was added at the end of a table cell whose words are in both documents.',
    pairId: 'table-cell-change',
    damage: (f) => edit(f, DOC, (x) => swap(x, /(<w:t xml:space="preserve">Hosting<\/w:t><\/w:r>)(<\/w:p><\/w:tc>)/, `$1${NOTE_ADDED}$2`)),
    caughtBy: ['completeness', 'cover-page'],
  },
  {
    id: 'static-row-note-over-plain-words',
    description: 'A removed table row shows its words as ordinary text, with only a note in the first cell to say the row is gone.',
    pairId: 'table-row-deleted',
    damage: (f) =>
      edit(f, DOC, (x) => {
        const table = /<w:tbl>.*<\/w:tbl>/s.exec(x)![0];
        if (table.split(DEL).length - 1 !== 4) throw new Error('broken case: expected two struck cells, each a text and a paragraph mark');
        const plain = table.split(DEL).join('<w:rPr/>');
        return x.replace(table, swap(plain, '<w:r><w:rPr/><w:t xml:space="preserve">Support</w:t></w:r>', `<w:r><w:t xml:space="preserve">Support</w:t></w:r>${note('¶ table row removed')}`));
      }),
    caughtBy: ['static-new', 'completeness', 'cover-page'],
  },
  {
    id: 'static-unrelated-move-pair',
    description: 'Unrelated deletion "reasonable" and insertion "exceptional" are marked as a matched move and the cover counts adjusted to agree.',
    pairId: 'one-word-change',
    damage: (f) =>
      edit(f, DOC, (x) =>
        swap(
          swap(
            swap(
              swap(
                swap(x, `<w:r>${DEL}<w:t>reasonable</w:t></w:r>`, '<w:r><w:rPr><w:dstrike/><w:color w:val="008000"/></w:rPr><w:t>reasonable</w:t></w:r>'),
                `<w:r>${INS}<w:t>exceptional</w:t></w:r>`,
                '<w:r><w:rPr><w:color w:val="008000"/><w:u w:val="double"/></w:rPr><w:t>exceptional</w:t></w:r>',
              ),
              'Insertions: 1<',
              'Insertions: 0<',
            ),
            'Deletions: 1<',
            'Deletions: 0<',
          ),
          'Moves: 0<',
          'Moves: 1<',
        ),
      ),
    caughtBy: ['cover-page'],
  },
];

/** Every check expected to fail: the direct ones, plus those that cannot run once a text check has failed. */
export function expectedStaticFailures(brokenCase: BrokenStaticCase): CheckId[] {
  const failing = new Set<CheckId>(brokenCase.caughtBy);
  if (failing.has('static-new')) {
    failing.add('formatting');
    failing.add('numbering');
  }
  if (failing.has('static-old')) {
    failing.add('format-marks');
    failing.add('numbering');
  }
  return [...failing].sort();
}

export function damageStatic(files: ZipEntries, brokenCase: BrokenStaticCase): void {
  brokenCase.damage(files);
}
