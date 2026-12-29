/**
 * The Producer's conversion of tracked changes into static redline formatting,
 * tested on hand-written Word XML. (Whether the result is *right* is the
 * Checker's job, tested separately; these tests pin down the conversion itself.)
 */
import { describe, expect, it } from 'vitest';
import { coverLines } from '../../src/producer/cover-page';
import { readOriginal } from '../../src/producer/original-reader';
import { convertPart, DEFAULT_STYLE_OPTIONS } from '../../src/producer/static-redline';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const doc = (body: string): string => `<w:document ${NS}><w:body>${body}</w:body></w:document>`;
const body = (xml: string): string => xml.replace(/^[\s\S]*<w:body>/, '').replace(/<\/w:body>[\s\S]*$/, '');
const convert = (inner: string, options = DEFAULT_STYLE_OPTIONS): { xml: string; counts: ReturnType<typeof convertPart>['counts']; formattingChanges: number } => {
  const result = convertPart(doc(inner), options);
  return { xml: body(result.xml), counts: result.counts, formattingChanges: result.formattingChanges };
};
const asWritten = { ...DEFAULT_STYLE_OPTIONS, deletionBeforeInsertion: false, unnumberRemovedParagraphs: false };

const INS = '<w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr>';
const DEL = '<w:rPr><w:strike/><w:color w:val="FF0000"/></w:rPr>';
const FROM = '<w:rPr><w:dstrike/><w:color w:val="008000"/></w:rPr>';
const TO = '<w:rPr><w:color w:val="008000"/><w:u w:val="double"/></w:rPr>';

describe('static redline conversion', () => {
  it('styles an insertion blue with a double underline and removes the tracked change', () => {
    const { xml, counts } = convert('<w:p><w:r><w:t>a </w:t></w:r><w:ins w:id="1"><w:r><w:t>new</w:t></w:r></w:ins></w:p>');
    expect(xml).toBe(`<w:p><w:r><w:t>a </w:t></w:r><w:r>${INS}<w:t>new</w:t></w:r></w:p>`);
    expect(counts).toEqual({ inserted: 1, deleted: 0, movedFrom: 0, movedTo: 0 });
  });

  it('styles a deletion red with a strikethrough and turns deleted text into ordinary text, keeping its spaces', () => {
    const { xml, counts } = convert('<w:p><w:del w:id="1"><w:r><w:delText xml:space="preserve"> old </w:delText></w:r></w:del></w:p>');
    expect(xml).toBe(`<w:p><w:r>${DEL}<w:t xml:space="preserve"> old </w:t></w:r></w:p>`);
    expect(counts.deleted).toBe(1);
  });

  it('styles moves green: double strikethrough at the origin, double underline at the destination, and removes the range markers', () => {
    const { xml, counts } = convert(
      '<w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr></w:pPr><w:moveFromRangeStart w:id="2" w:name="m"/><w:moveFrom w:id="3"><w:r><w:t>Clause.</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="2"/></w:p>' +
        '<w:p><w:r><w:t>Kept.</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:rPr><w:ins w:id="4"/></w:rPr></w:pPr><w:moveToRangeStart w:id="5" w:name="m"/><w:moveTo w:id="6"><w:r><w:t>Clause.</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="5"/></w:p>',
      asWritten,
    );
    expect(xml).toBe(
      `<w:p><w:pPr>${FROM}</w:pPr><w:r>${FROM}<w:t>Clause.</w:t></w:r></w:p>` + '<w:p><w:r><w:t>Kept.</w:t></w:r></w:p>' + `<w:p><w:pPr>${TO}</w:pPr><w:r>${TO}<w:t>Clause.</w:t></w:r></w:p>`,
    );
    // The paragraph mark of a moved paragraph belongs to the move: one move, no stray insertion or deletion.
    expect(counts).toEqual({ inserted: 0, deleted: 0, movedFrom: 1, movedTo: 1 });
  });

  it('keeps existing formatting and overrides only what the change style defines', () => {
    const { xml } = convert('<w:p><w:del w:id="1"><w:r><w:rPr><w:b/><w:dstrike/><w:color w:val="333333"/><w:sz w:val="28"/><w:u w:val="single"/></w:rPr><w:delText>x</w:delText></w:r></w:del></w:p>');
    expect(xml).toBe('<w:p><w:r><w:rPr><w:b/><w:strike/><w:color w:val="FF0000"/><w:sz w:val="28"/><w:u w:val="single"/></w:rPr><w:t>x</w:t></w:r></w:p>');
  });

  it('styles the paragraph mark of an inserted or deleted paragraph, so its number takes the colour too', () => {
    const { xml } = convert('<w:p><w:pPr><w:jc w:val="left"/><w:rPr><w:ins w:id="1"/></w:rPr></w:pPr><w:ins w:id="2"><w:r><w:t>New.</w:t></w:r></w:ins></w:p>');
    expect(xml).toBe(`<w:p><w:pPr><w:jc w:val="left"/>${INS}</w:pPr><w:r>${INS}<w:t>New.</w:t></w:r></w:p>`);
  });

  it('removes formatting-change and numbering-change records, keeping the new state', () => {
    const { xml } = convert(
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/><w:numberingChange w:id="1" w:original="(c)"/></w:numPr><w:jc w:val="center"/><w:pPrChange w:id="2"><w:pPr/></w:pPrChange></w:pPr>' +
        '<w:r><w:rPr><w:b/><w:rPrChange w:id="3"><w:rPr/></w:rPrChange></w:rPr><w:t>Bold now</w:t></w:r></w:p>',
    );
    expect(xml).toBe('<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Bold now</w:t></w:r></w:p>');
  });

  it('removes row and cell change flags, leaving the rows and cells in place', () => {
    const { xml } = convert(
      '<w:tbl><w:tr><w:trPr><w:ins w:id="1"/></w:trPr><w:tc><w:tcPr><w:cellIns w:id="2"/></w:tcPr><w:p><w:pPr><w:rPr><w:ins w:id="3"/></w:rPr></w:pPr><w:ins w:id="4"><w:r><w:t>x</w:t></w:r></w:ins></w:p></w:tc></w:tr></w:tbl>',
    );
    expect(xml).toBe(`<w:tbl><w:tr><w:trPr/><w:tc><w:tcPr/><w:p><w:pPr>${INS}</w:pPr><w:r>${INS}<w:t>x</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`);
  });

  it('leaves no tracked-change markup of any kind', () => {
    const { xml } = convert(
      '<w:p><w:pPr><w:rPr><w:del w:id="1"/></w:rPr><w:sectPr><w:sectPrChange w:id="9"><w:sectPr/></w:sectPrChange></w:sectPr></w:pPr><w:ins w:id="2"><w:r><w:t>a</w:t></w:r></w:ins><w:del w:id="3"><w:r><w:delText>b</w:delText><w:delInstrText>REF</w:delInstrText></w:r></w:del>' +
        '<w:moveFrom w:id="4"><w:r><w:t>c</w:t></w:r></w:moveFrom><w:moveTo w:id="5"><w:r><w:t>d</w:t></w:r></w:moveTo></w:p>',
    );
    expect(xml).not.toMatch(/<w:(ins|del|moveFrom|moveTo|delText|delInstrText|\w+Change|move\w+Range\w+)\b/);
  });

  it('comment anchors are kept exactly where they were', () => {
    const { xml } = convert('<w:p><w:commentRangeStart w:id="0"/><w:ins w:id="1"><w:r><w:t>a</w:t></w:r></w:ins><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>');
    expect(xml).toBe(`<w:p><w:commentRangeStart w:id="0"/><w:r>${INS}<w:t>a</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>`);
  });

  it('styles everything inside a deleted text box, including its own paragraphs', () => {
    const { xml, counts } = convert('<w:p><w:del w:id="1"><w:r><w:pict><w:txbxContent><w:p><w:r><w:t>in box</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:del></w:p>', asWritten);
    expect(xml).toBe(`<w:p><w:r>${DEL}<w:pict><w:txbxContent><w:p><w:pPr>${DEL}</w:pPr><w:r>${DEL}<w:t>in box</w:t></w:r></w:p></w:txbxContent></w:pict></w:r></w:p>`);
    expect(counts.deleted).toBe(1);
  });
});

describe('the note of a paragraph mark that came or went', () => {
  // The note: its own style, the shading of a formatting change, and what it says. Nothing else.
  const NOTE = (says: string): string => `<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"/><w:highlight w:val="none"/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/></w:rPr><w:t xml:space="preserve">${says}</w:t></w:r>`;
  const ADDED = NOTE('¶ break added');
  const REMOVED = NOTE('¶ break removed');
  const NONE = { inserted: 0, deleted: 0, movedFrom: 0, movedTo: 0 };
  const mark = (flag: string, more = ''): string => `<w:pPr><w:rPr><w:${flag} w:id="1"/>${more}</w:rPr></w:pPr>`;
  /** A paragraph mark left plain: the note says what happened to it. */
  const PLAIN = '<w:pPr><w:rPr/></w:pPr>';
  /** (The last paragraph mark of the text can neither come nor go, so each case is followed by a paragraph that stays.) */
  const AFTER = '<w:p><w:r><w:t>After.</w:t></w:r></w:p>';
  const notes = (xml: string): number => (xml.match(/RedlineParagraphSign/g) ?? []).length;
  const ins = (inner: string): string => `<w:ins w:id="2"><w:r>${inner}</w:r></w:ins>`;
  const del = (inner: string): string => `<w:del w:id="3"><w:r>${inner}</w:r></w:del>`;

  it('a paragraph break added after unchanged text (a clause divided in two): a note at the very end, the mark left plain, counted as a formatting change', () => {
    const { xml, counts, formattingChanges } = convert(`<w:p>${mark('ins')}<w:r><w:t>First half.</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p><w:p><w:r><w:t>Second half.</w:t></w:r></w:p>`);
    expect(xml).toBe(`<w:p>${PLAIN}<w:r><w:t>First half.</w:t></w:r><w:bookmarkEnd w:id="7"/>${ADDED}</w:p><w:p><w:r><w:t>Second half.</w:t></w:r></w:p>`);
    // A change of layout: no insertion, no deletion.
    expect(counts).toEqual(NONE);
    expect(formattingChanges).toBe(1);
  });

  it('a paragraph break removed (two clauses joined): a note saying so', () => {
    const { xml, counts, formattingChanges } = convert(`<w:p>${mark('del')}<w:r><w:t>First.</w:t></w:r></w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`, asWritten);
    expect(xml).toBe(`<w:p>${PLAIN}<w:r><w:t>First.</w:t></w:r>${REMOVED}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`);
    expect(counts).toEqual(NONE);
    expect(formattingChanges).toBe(1);
  });

  it('an empty paragraph added or removed: a note, for it holds nothing else that could show the change', () => {
    expect(convert(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p>${mark('ins')}</w:p>${AFTER}`).xml).toBe(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p>${PLAIN}${ADDED}</w:p>${AFTER}`);
    expect(convert(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p>${mark('del')}</w:p>${AFTER}`, asWritten).xml).toBe(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p>${PLAIN}${REMOVED}</w:p>${AFTER}`);
    // The empty piece of text the engine writes in a paragraph it adds empty prints nothing, and goes: it would stand there as an insertion of its own.
    const engine = convert(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p>${mark('ins')}${ins('<w:t xml:space="preserve"/>')}</w:p>${AFTER}`);
    expect(engine.xml).toBe(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p>${PLAIN}${ADDED}</w:p>${AFTER}`);
    expect(engine.counts).toEqual(NONE);
  });

  it('no note where a whole paragraph of words came or went with its mark: the words show it, and the mark is formatted as that change', () => {
    expect(notes(convert(`<w:p>${mark('ins')}${ins('<w:t>New clause.</w:t>')}</w:p>${AFTER}`).xml)).toBe(0);
    expect(notes(convert(`<w:p>${mark('del')}${del('<w:delText>Old clause.</w:delText>')}</w:p>${AFTER}`, asWritten).xml)).toBe(0);
    const moved = convert(
      `<w:p>${mark('del')}<w:moveFromRangeStart w:id="2" w:name="m"/><w:moveFrom w:id="3"><w:r><w:t>Clause.</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="2"/></w:p>` +
        `<w:p><w:r><w:t>Kept.</w:t></w:r></w:p><w:p>${mark('ins').replace('w:id="1"', 'w:id="4"')}<w:moveToRangeStart w:id="5" w:name="m"/><w:moveTo w:id="6"><w:r><w:t>Clause.</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="5"/></w:p>${AFTER}`,
      asWritten,
    );
    expect(notes(moved.xml)).toBe(0);
    // (Each of those marks is indeed shown as changed: the cases are real ones.)
    expect(moved.xml.match(/<w:pPr><w:rPr><w:/g)).toHaveLength(2);
  });

  it('a note wherever words changed beside the break and no whole paragraph came or went (found by the independent review)', () => {
    // Words added at the end of a paragraph, and a new break after them: "kept" / "After." was one paragraph.
    const tail = convert(`<w:p>${mark('ins')}<w:r><w:t>kept </w:t></w:r>${ins('<w:t>added at the end</w:t>')}</w:p>${AFTER}`);
    expect(tail.xml).toContain(`<w:t>added at the end</w:t></w:r>${ADDED}</w:p>`);
    expect(tail.counts).toEqual({ ...NONE, inserted: 1 });
    expect(tail.formattingChanges).toBe(1);
    // "A. B." became "A." and "However, B.": the new word is blue, and the break gets its own note.
    const however = convert(`<w:p>${mark('ins')}<w:r><w:t>A.</w:t></w:r></w:p><w:p>${ins('<w:t>However, </w:t>')}<w:r><w:t>B.</w:t></w:r></w:p>`);
    expect(however.xml).toBe(`<w:p>${PLAIN}<w:r><w:t>A.</w:t></w:r>${ADDED}</w:p><w:p><w:r>${INS}<w:t>However, </w:t></w:r><w:r><w:t>B.</w:t></w:r></w:p>`);
    // "A. B." became "A. More." and "B.".
    const more = convert(`<w:p>${mark('ins')}<w:r><w:t>A.</w:t></w:r>${ins('<w:t> More.</w:t>')}</w:p><w:p><w:r><w:t>B.</w:t></w:r></w:p>`);
    expect(more.xml).toContain(`<w:t> More.</w:t></w:r>${ADDED}</w:p>`);
    // One paragraph divided in two with a whole new clause set between the halves: two breaks came and one whole
    // paragraph, so one break is shown by the clause and the other by a note.
    const { xml, counts } = convert(`<w:p>${mark('ins')}<w:r><w:t>Kept.</w:t></w:r></w:p><w:p>${mark('ins')}${ins('<w:t>New clause.</w:t>')}</w:p>${AFTER}`);
    expect(xml).toBe(`<w:p>${PLAIN}<w:r><w:t>Kept.</w:t></w:r>${ADDED}</w:p><w:p><w:pPr>${INS}</w:pPr><w:r>${INS}<w:t>New clause.</w:t></w:r></w:p>${AFTER}`);
    expect(counts).toEqual({ ...NONE, inserted: 1 });
    // A clause added, and an empty line after it that is no part of a block of added clauses: the line gets a note.
    const trailing = convert(`<w:p><w:r><w:t>Kept.</w:t></w:r></w:p><w:p>${mark('ins')}${ins('<w:t>One.</w:t>')}</w:p><w:p>${mark('ins')}</w:p>${AFTER}`);
    expect(trailing.xml).toContain(`<w:p>${PLAIN}${ADDED}</w:p>${AFTER}`);
    expect(notes(trailing.xml)).toBe(1);
  });

  it('a break that moved with nothing else is said to be removed where it stood and added where it stands: no wording claims a move', () => {
    const from = convert(`<w:p><w:pPr><w:rPr><w:moveFrom w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>First.</w:t></w:r></w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`, asWritten);
    expect(from.xml).toContain(`<w:t>First.</w:t></w:r>${REMOVED}</w:p>`);
    const to = convert(`<w:p><w:pPr><w:rPr><w:moveTo w:id="1" w:author="a" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>First.</w:t></w:r></w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`, asWritten);
    expect(to.xml).toContain(`<w:t>First.</w:t></w:r>${ADDED}</w:p>`);
    expect(from.xml + to.xml).not.toMatch(/moved (from|to)/);
  });

  it('the struck space stays where the next line would otherwise print nothing of the old text: a comment mark is not text (third review)', () => {
    const SPACE = del('<w:delText xml:space="preserve"> </w:delText>');
    const comment = '<w:r><w:commentReference w:id="7"/></w:r>';
    const { xml } = convert(`<w:p>${mark('ins')}<w:r><w:t>Alpha stays.</w:t></w:r></w:p><w:p>${SPACE}${comment}</w:p>`);
    expect(xml).toContain(`${ADDED}</w:p><w:p><w:r>${DEL}<w:t xml:space="preserve"> </w:t></w:r>${comment}</w:p>`);
    // (With words after the space it is left out, as before.)
    const words = convert(`<w:p>${mark('ins')}<w:r><w:t>Alpha stays.</w:t></w:r></w:p><w:p>${SPACE}<w:r><w:t>Beta.</w:t></w:r></w:p>`);
    expect(words.xml).toContain(`${ADDED}</w:p><w:p><w:r><w:t>Beta.</w:t></w:r></w:p>`);
  });

  it('a note is a formatting change of its own, whatever shaded text stands before it', () => {
    const shaded = '<w:r><w:rPr><w:b/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/></w:rPr><w:t>Bold now.</w:t></w:r>';
    const { xml, formattingChanges } = convert(`<w:p>${mark('ins')}${shaded}</w:p>${AFTER}`);
    expect(notes(xml)).toBe(1);
    expect(formattingChanges).toBe(2);
  });

  it('an empty line inside a block of added clauses needs nothing: the clauses on both sides show it', () => {
    const block = convert(`<w:p><w:r><w:t>Kept.</w:t></w:r></w:p><w:p>${mark('ins')}${ins('<w:t>One.</w:t>')}</w:p><w:p>${mark('ins')}</w:p><w:p>${mark('ins')}${ins('<w:t>Two.</w:t>')}</w:p>${AFTER}`);
    expect(notes(block.xml)).toBe(0);
    expect(block.xml).toContain(`<w:p><w:pPr>${INS}</w:pPr></w:p>`);
    expect(block.counts).toEqual({ ...NONE, inserted: 1 });
  });

  it('a note where the words beside the mark show a different change, or are not marked, or where the change holds no words', () => {
    // Deleted words, then a paragraph break that was added: the struck words do not show the break.
    const mixed = convert(`<w:p>${mark('ins')}<w:r><w:t>kept </w:t></w:r>${del('<w:delText>dropped</w:delText>')}</w:p>${AFTER}`, asWritten);
    expect(mixed.xml).toContain(`<w:t>dropped</w:t></w:r>${ADDED}</w:p>${AFTER}`);
    expect(mixed.counts).toEqual({ ...NONE, deleted: 1 });
    // An inserted tab, or an inserted blank, is no word: the break gets its note, and the tab or blank stays marked as what it is.
    for (const blank of ['<w:tab/>', '<w:t> </w:t>', '<w:t>&#160;</w:t>']) {
      const { xml, counts } = convert(`<w:p>${mark('ins')}<w:r><w:t>kept</w:t></w:r>${ins(blank)}</w:p>${AFTER}`);
      expect(notes(xml)).toBe(1);
      expect(xml).toContain(`<w:r>${INS}`);
      expect(counts).toEqual({ ...NONE, inserted: 1 });
    }
    // Marked words, then a blank that is not marked (kept or not by Word, or a non-breaking one): the mark is a
    // change of its own. (Found by the independent review: an ordinary edit, and no sign was printed.)
    for (const blank of ['<w:t xml:space="preserve"> </w:t>', '<w:t> </w:t>', '<w:t>&#160;</w:t>', '<w:t/>']) {
      expect(notes(convert(`<w:p>${mark('ins')}${ins('<w:t>added</w:t>')}<w:r>${blank}</w:r></w:p>${AFTER}`).xml)).toBe(1);
    }
  });

  it('what prints nothing between the words and the mark does not part them: an inserted paragraph ending in a field needs no note', () => {
    const field = '<w:ins w:id="2"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF a </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>4.2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:ins>';
    expect(notes(convert(`<w:p>${mark('ins')}${field}</w:p>${AFTER}`).xml)).toBe(0);
    // (The same paragraph with unchanged text last does get one: the case is a real one.)
    expect(notes(convert(`<w:p>${mark('ins')}${field}<w:r><w:t> kept</w:t></w:r></w:p>${AFTER}`).xml)).toBe(1);
  });

  it('the note looks the same whatever the paragraph mark looks like: its style states its look, and the mark keeps its own', () => {
    const own = '<w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/><w:b/><w:vanish/><w:sz w:val="2"/>';
    const { xml } = convert(`<w:p>${mark('ins', own)}<w:r><w:t>Text.</w:t></w:r></w:p>${AFTER}`);
    expect(xml).toBe(`<w:p><w:pPr><w:rPr>${own}</w:rPr></w:pPr><w:r><w:t>Text.</w:t></w:r>${ADDED}</w:p>${AFTER}`);
  });

  it('the space that went where a clause was divided, or came where two were joined, is left out: the note stands for it', () => {
    const SPACE = '<w:delText xml:space="preserve"> </w:delText>';
    // The space stood between the two sentences: at the start of what is now the second paragraph, or at the end of the first.
    const after = convert(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:p>${del(SPACE)}<w:r><w:t>Second.</w:t></w:r></w:p>`);
    expect(after.xml).toBe(`<w:p>${PLAIN}<w:r><w:t>First.</w:t></w:r>${ADDED}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`);
    expect(after.counts).toEqual(NONE);
    const before = convert(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r>${del(SPACE)}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`);
    expect(before.xml).toBe(`<w:p>${PLAIN}<w:r><w:t>First.</w:t></w:r>${ADDED}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`);
    // Two clauses joined, with a space (or two) put between them.
    const joined = convert(`<w:p>${mark('del')}<w:r><w:t>First.</w:t></w:r>${ins('<w:t xml:space="preserve">  </w:t>')}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`, asWritten);
    expect(joined.xml).toBe(`<w:p>${PLAIN}<w:r><w:t>First.</w:t></w:r>${REMOVED}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`);
    expect(joined.counts).toEqual(NONE);
  });

  it('any other changed space stays marked: one that is part of a change of words, one that is not at the break, one of another sort, one of the same kind as the break', () => {
    const SPACE = '<w:delText xml:space="preserve"> </w:delText>';
    const kept = (input: string, expected: Partial<typeof NONE>): void => {
      const { xml, counts } = convert(input, asWritten);
      expect(notes(xml)).toBe(1);
      expect(counts).toEqual({ ...NONE, ...expected });
    };
    // The space went together with a word.
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:p>${del(SPACE)}${del('<w:delText>Then</w:delText>')}<w:r><w:t>Second.</w:t></w:r></w:p>`, { deleted: 1 });
    // Words that stay stand between the space and the break.
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r>${del(SPACE)}<w:r><w:t>half.</w:t></w:r></w:p>`, { deleted: 1 });
    // A non-breaking space, a tab.
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:p>${del('<w:delText>&#160;</w:delText>')}<w:r><w:t>Second.</w:t></w:r></w:p>`, { deleted: 1 });
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:p>${del('<w:tab/>')}<w:r><w:t>Second.</w:t></w:r></w:p>`, { deleted: 1 });
    // A space added before a break that was added: it is in the modified document, at the end of the line.
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r>${ins('<w:t xml:space="preserve"> </w:t>')}</w:p><w:p><w:r><w:t>Second.</w:t></w:r></w:p>`, { inserted: 1 });
    // A space inside a link.
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:p><w:hyperlink w:anchor="a">${del(SPACE)}</w:hyperlink><w:r><w:t>Second.</w:t></w:r></w:p>`, { deleted: 1 });
    // The paragraph after the break is not the next thing: it stands inside a content control.
    kept(`<w:p>${mark('ins')}<w:r><w:t>First.</w:t></w:r></w:p><w:sdt><w:sdtContent><w:p>${del(SPACE)}<w:r><w:t>Second.</w:t></w:r></w:p></w:sdtContent></w:sdt>${AFTER}`, { deleted: 1 });
  });

  it('a text box inside a paragraph is its own text: its marked words do not stand in for the outer paragraph\'s mark, nor the other way round', () => {
    const box = (inner: string): string => `<w:r><w:pict><w:txbxContent>${inner}</w:txbxContent></w:pict></w:r>`;
    // Outer mark added after unchanged text; the box holds inserted text: the outer paragraph still needs its note.
    const outer = convert(`<w:p>${mark('ins')}<w:r><w:t>Outer.</w:t></w:r>${box(`<w:p>${ins('<w:t>in the box</w:t>')}</w:p>`)}</w:p>${AFTER}`).xml;
    expect(notes(outer)).toBe(1);
    expect(outer.endsWith(`</w:pict></w:r>${ADDED}</w:p>${AFTER}`)).toBe(true);
    // The box's own paragraph was divided; the outer paragraph is unchanged: one note, inside the box.
    const inner = convert(`<w:p><w:r><w:t>Outer.</w:t></w:r>${box(`<w:p>${mark('ins')}<w:r><w:t>in the box</w:t></w:r></w:p><w:p><w:r><w:t>second</w:t></w:r></w:p>`)}</w:p>`).xml;
    expect(notes(inner)).toBe(1);
    expect(inner).toContain(`<w:t>in the box</w:t></w:r>${ADDED}</w:p><w:p><w:r><w:t>second</w:t>`);
  });

  it('a table row that was added or removed: its empty cells need nothing where another cell holds words; a row with no words says so once, in its first cell', () => {
    const ROW_ADDED = NOTE('¶ table row added');
    const ROW_REMOVED = NOTE('¶ table row removed');
    const KEPT = '<w:tr><w:tc><w:p><w:r><w:t>kept</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>kept</w:t></w:r></w:p></w:tc></w:tr>';
    const table = (flag: string, cells: string): string => `<w:tbl>${KEPT}<w:tr><w:trPr><w:${flag} w:id="5"/></w:trPr>${cells}</w:tr></w:tbl>${AFTER}`;
    const words = convert(table('ins', `<w:tc><w:p>${mark('ins')}${ins('<w:t>words</w:t>')}</w:p></w:tc><w:tc><w:p/></w:tc>`));
    expect(notes(words.xml)).toBe(0);
    expect(words.xml).toContain(`<w:tc><w:p><w:pPr>${INS}</w:pPr></w:p></w:tc>`);
    expect(words.counts).toEqual({ ...NONE, inserted: 1 });
    // No words anywhere in the row: one note, and no paragraph mark of the row formatted as a change.
    const empty = convert(table('ins', '<w:tc><w:p/></w:tc><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc>'));
    expect(empty.xml).toContain(`<w:tr><w:trPr/><w:tc><w:p>${ROW_ADDED}</w:p></w:tc><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr>`);
    expect(empty.counts).toEqual(NONE);
    expect(empty.formattingChanges).toBe(1);
    const removed = convert(table('del', '<w:tc><w:p/></w:tc><w:tc><w:p/></w:tc>'), asWritten);
    expect(removed.xml).toContain(`<w:tr><w:trPr/><w:tc><w:p>${ROW_REMOVED}</w:p></w:tc><w:tc><w:p/></w:tc></w:tr>`);
    expect(removed.counts).toEqual(NONE);
    // A cell in a content control (a tick-box cell) is a cell of the row like any other.
    const control = convert(table('ins', '<w:sdt><w:sdtPr/><w:sdtContent><w:tc><w:p/></w:tc></w:sdtContent></w:sdt><w:tc><w:p/></w:tc>'));
    expect(control.xml).toContain(`<w:tc><w:p>${ROW_ADDED}</w:p></w:tc></w:sdtContent></w:sdt><w:tc><w:p/></w:tc>`);
    expect(notes(control.xml)).toBe(1);
    // A tab or a blank in the row is no word: the row still says so itself, and the tab stays marked as what it is.
    const tab = convert(table('ins', `<w:tc><w:p>${mark('ins')}${ins('<w:tab/>')}</w:p></w:tc><w:tc><w:p/></w:tc>`));
    expect(notes(tab.xml)).toBe(1);
    expect(tab.xml).toContain(`<w:tc><w:p>${PLAIN}<w:r>${INS}<w:tab/></w:r>${ROW_ADDED}</w:p></w:tc>`);
    // An empty line above the last one in a cell is a paragraph break of its own: it keeps its own note.
    const lines = convert(table('ins', `<w:tc><w:p>${mark('ins')}</w:p><w:p/></w:tc><w:tc><w:p/></w:tc>`));
    expect(lines.xml).toContain(`<w:tc><w:p>${PLAIN}${ADDED}</w:p><w:p>${ROW_ADDED}</w:p></w:tc><w:tc><w:p/></w:tc>`);
    expect(lines.formattingChanges).toBe(2);
    // A table inside the row came with it: each of its rows says so, and then the outer row.
    const INNER = '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>';
    const nested = convert(table('ins', `<w:tc>${INNER}<w:p/></w:tc><w:tc><w:p/></w:tc>`));
    expect(nested.xml).toContain(`<w:tc><w:tbl><w:tr><w:tc><w:p>${ROW_ADDED}</w:p></w:tc></w:tr></w:tbl><w:p>${ROW_ADDED}</w:p></w:tc><w:tc><w:p/></w:tc>`);
    // An empty line added to a cell of a row that stays is a paragraph break, not a row.
    const line = convert(`<w:tbl><w:tr><w:tc><w:p>${mark('ins')}<w:r><w:t>kept</w:t></w:r></w:p><w:p/></w:tc></w:tr></w:tbl>${AFTER}`);
    // (Which of the two marks is the new one is settled in one form beforehand, paragraph-marks.ts: the cell's last mark is the cell.)
    expect(line.xml).toContain(`<w:t>kept</w:t></w:r></w:p><w:p>${PLAIN}${ADDED}</w:p></w:tc>`);
    expect(notes(line.xml)).toBe(1);
  });
});

describe('layout options', () => {
  const replaced = '<w:p><w:r><w:t>with </w:t></w:r><w:ins w:id="1"><w:r><w:t>new</w:t></w:r></w:ins><w:del w:id="2"><w:r><w:delText>old</w:delText></w:r></w:del><w:r><w:t> care</w:t></w:r></w:p>';

  it('by default shows the deleted text before the inserted text', () => {
    expect(convert(replaced).xml).toBe(`<w:p><w:r><w:t>with </w:t></w:r><w:r>${DEL}<w:t>old</w:t></w:r><w:r>${INS}<w:t>new</w:t></w:r><w:r><w:t> care</w:t></w:r></w:p>`);
  });

  it('can keep the order the engine wrote', () => {
    expect(convert(replaced, asWritten).xml).toBe(`<w:p><w:r><w:t>with </w:t></w:r><w:r>${INS}<w:t>new</w:t></w:r><w:r>${DEL}<w:t>old</w:t></w:r><w:r><w:t> care</w:t></w:r></w:p>`);
  });

  it('does not reorder changes that are separated by unchanged text', () => {
    const apart = '<w:p><w:ins w:id="1"><w:r><w:t>new</w:t></w:r></w:ins><w:r><w:t> kept </w:t></w:r><w:del w:id="2"><w:r><w:delText>old</w:delText></w:r></w:del></w:p>';
    expect(convert(apart).xml).toBe(`<w:p><w:r>${INS}<w:t>new</w:t></w:r><w:r><w:t> kept </w:t></w:r><w:r>${DEL}<w:t>old</w:t></w:r></w:p>`);
  });

  it('by default takes automatic numbering off a deleted paragraph, and only off a deleted paragraph', () => {
    const numbered = (mark: string, content: string): string => `<w:p><w:pPr><w:pStyle w:val="List"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>${mark}</w:pPr>${content}</w:p>`;
    const input = numbered('<w:rPr><w:del w:id="1"/></w:rPr>', '<w:del w:id="2"><w:r><w:delText>gone</w:delText></w:r></w:del>') + numbered('', '<w:r><w:t>stays</w:t></w:r>') + numbered('<w:rPr><w:ins w:id="3"/></w:rPr>', '<w:ins w:id="4"><w:r><w:t>new</w:t></w:r></w:ins>');
    const { xml } = convert(input);
    const paragraphs = xml.match(/<w:p>.*?<\/w:p>/g)!;
    expect(paragraphs[0]).toContain('<w:pStyle w:val="List"/><w:numPr><w:numId w:val="0"/></w:numPr>');
    expect(paragraphs[1]).toContain('<w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>');
    expect(paragraphs[2]).toContain('<w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr>');
  });
});

describe('counting changes', () => {
  const p = (inner: string, mark = ''): string => `<w:p>${mark ? `<w:pPr><w:rPr><w:${mark} w:id="9"/></w:rPr></w:pPr>` : ''}${inner}</w:p>`;
  const ins = (t: string): string => `<w:ins w:id="1"><w:r><w:t>${t}</w:t></w:r></w:ins>`;
  const del = (t: string): string => `<w:del w:id="2"><w:r><w:delText>${t}</w:delText></w:r></w:del>`;
  const plain = (t: string): string => `<w:r><w:t>${t}</w:t></w:r>`;

  it('a replaced word is one deletion and one insertion', () => {
    expect(convert(p(plain('a ') + ins('new') + del('old') + plain(' b'))).counts).toEqual({ inserted: 1, deleted: 1, movedFrom: 0, movedTo: 0 });
  });

  it('pieces of one change split across runs count once', () => {
    expect(convert(p(ins('one ') + ins('two'))).counts.inserted).toBe(1);
  });

  it('changes separated by unchanged text count separately', () => {
    expect(convert(p(ins('one') + plain(' kept ') + ins('two'))).counts.inserted).toBe(2);
  });

  it('several whole paragraphs inserted together are one insertion', () => {
    expect(convert(p(plain('before')) + p(ins('first'), 'ins') + p(ins('second'), 'ins') + p(plain('after'))).counts.inserted).toBe(1);
  });

  it('an inserted table row is one insertion however many cells it has', () => {
    const cell = (t: string): string => `<w:tc>${p(ins(t), 'ins')}</w:tc>`;
    expect(convert(`<w:tbl><w:tr><w:tc>${p(plain('kept'))}</w:tc></w:tr><w:tr><w:trPr><w:ins w:id="5"/></w:trPr>${cell('a')}${cell('b')}</w:tr></w:tbl>`).counts.inserted).toBe(1);
  });

  it('changes in different footnotes count separately', () => {
    const xml = `<w:footnotes ${NS}><w:footnote w:id="1">${p(ins('a'))}</w:footnote><w:footnote w:id="2">${p(ins('b'))}</w:footnote></w:footnotes>`;
    expect(convertPart(xml).counts.inserted).toBe(2);
  });
});

describe('cover page', () => {
  it('states both file names, the time, a legend of each style, and the counts', () => {
    const lines = coverLines({ originalName: 'v1.docx', modifiedName: 'v2.docx', comparedAt: '23 November 2026 at 14:05', insertions: 3, deletions: 2, moves: 1, formattingChanges: 4 }).map((l) => l.text);
    expect(lines).toEqual([
      'Comparison of documents',
      'Original: v1.docx',
      'Modified: v2.docx',
      'Compared: 23 November 2026 at 14:05',
      'Legend',
      'Inserted text',
      'Deleted text',
      'Text moved from here',
      'Text moved to here',
      'Text whose formatting changed',
      '¶ paragraph break or table row changed',
      'Changes',
      'Insertions: 3',
      'Deletions: 2',
      'Moves: 1',
      'Formatting changes: 4',
    ]);
  });
});

describe('original-reader numbering', () => {
  it('inherits numId and ilvl separately across styles and formats cross-level none as empty string', () => {
    const stylesXml =
      `<w:styles ${NS}>` +
      `<w:style w:type="paragraph" w:styleId="ClauseL1"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="ClauseL2"><w:basedOn w:val="ClauseL1"/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr></w:style>` +
      `</w:styles>`;
    const numberingXml =
      `<w:numbering ${NS}>` +
      `<w:abstractNum w:abstractNumId="1">` +
      `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>` +
      `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>` +
      `</w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="2">` +
      `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>` +
      `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="none"/><w:lvlText w:val="%2"/></w:lvl>` +
      `<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3%2."/></w:lvl>` +
      `</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>` +
      `<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>` +
      `</w:numbering>`;
    const docXml = doc(
      `<w:p><w:pPr><w:pStyle w:val="ClauseL1"/></w:pPr><w:r><w:t>Top</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="ClauseL2"/></w:pPr><w:r><w:t>Sub</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="ClauseL1"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr><w:r><w:t>DirectSub</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>CrossNone</w:t></w:r></w:p>`,
    );
    const info = readOriginal([{ xml: docXml, isMain: true }], stylesXml, numberingXml);
    expect(info.bodyNumbers).toEqual(['1.', '1.1', '1.2', '1.']);
  });
});
