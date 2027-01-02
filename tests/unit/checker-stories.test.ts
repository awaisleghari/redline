/**
 * The Checker's own accept-all / reject-all reading, tested directly on
 * hand-written Word XML with known answers.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/checker/package';
import { MARK, readStories, type View } from '../../src/checker/stories';

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

interface Extra {
  footnotes?: string;
  endnotes?: string;
  header?: string;
  styles?: string;
  numbering?: string;
}

async function pkg(body: string, extra: Extra = {}): Promise<DocxPackage> {
  const zip = new JSZip();
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  const rels: string[] = [];
  if (extra.styles !== undefined) {
    rels.push(`<Relationship Id="rSt" Type="${REL}/styles" Target="styles.xml"/>`);
    zip.file('word/styles.xml', `<w:styles ${NS}>${extra.styles}</w:styles>`);
  }
  if (extra.numbering !== undefined) {
    rels.push(`<Relationship Id="rNum" Type="${REL}/numbering" Target="numbering.xml"/>`);
    zip.file('word/numbering.xml', `<w:numbering ${NS}>${extra.numbering}</w:numbering>`);
  }
  if (extra.footnotes !== undefined) {
    rels.push(`<Relationship Id="rFn" Type="${REL}/footnotes" Target="footnotes.xml"/>`);
    zip.file('word/footnotes.xml', `<w:footnotes ${NS}>${extra.footnotes}</w:footnotes>`);
  }
  if (extra.endnotes !== undefined) {
    rels.push(`<Relationship Id="rEn" Type="${REL}/endnotes" Target="endnotes.xml"/>`);
    zip.file('word/endnotes.xml', `<w:endnotes ${NS}>${extra.endnotes}</w:endnotes>`);
  }
  if (extra.header !== undefined) {
    rels.push(`<Relationship Id="rHd" Type="${REL}/header" Target="header1.xml"/>`);
    zip.file('word/header1.xml', `<w:hdr ${NS}>${extra.header}</w:hdr>`);
  }
  zip.file('word/_rels/document.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  zip.file('word/document.xml', `<w:document ${NS}><w:body>${body}</w:body></w:document>`);
  return DocxPackage.open(await zip.generateAsync({ type: 'uint8array' }));
}

async function read(body: string, view: View, extra: Extra = {}): Promise<Record<string, string[]>> {
  const reading = readStories(await pkg(body, extra), view);
  expect(reading.problems).toEqual([]);
  return Object.fromEntries(reading.stories.map((s) => [s.key, s.paragraphs]));
}

const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const ins = (inner: string): string => `<w:ins w:id="1" w:author="a">${inner}</w:ins>`;
const del = (text: string): string => `<w:del w:id="2" w:author="a"><w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;
const mark = (kind: string): string => `<w:pPr><w:rPr><w:${kind} w:id="3" w:author="a"/></w:rPr></w:pPr>`;

describe('reading text', () => {
  it('joins runs and keeps every character, including spaces, tabs and line breaks', async () => {
    const body = p(`${r('Pay ')}${r('$300,000')}<w:r><w:tab/><w:t xml:space="preserve"> now</w:t><w:br/><w:t>then</w:t><w:noBreakHyphen/><w:t>later</w:t></w:r>`);
    expect((await read(body, 'accepted')).body).toEqual(['Pay $300,000\t now\nthen‑later']);
  });

  it('keeps empty paragraphs as paragraphs', async () => {
    expect((await read(p(r('One')) + p('') + p(r('Two')), 'accepted')).body).toEqual(['One', '', 'Two']);
  });

  it('reads a field as its code and its result, so neither can change unnoticed', async () => {
    const body = p(`${r('See clause ')}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> REF _Ref1 </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r('7.2')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`);
    expect((await read(body, 'accepted')).body).toEqual([`See clause ${MARK.fieldBegin} REF _Ref1 ${MARK.fieldResult}7.2${MARK.fieldEnd}`]);
  });

  it('drops outer spaces of text that is not marked to preserve them, exactly as Word does', async () => {
    const body = p('<w:r><w:t xml:space="preserve">kept </w:t></w:r><w:r><w:t>dropped </w:t></w:r><w:r><w:t>end</w:t></w:r>');
    expect((await read(body, 'accepted')).body).toEqual(['kept droppedend']);
  });

  it('tells a page break and a column break from a line break', async () => {
    const body = p(`${r('a')}<w:r><w:br/></w:r>${r('b')}<w:r><w:br w:type="page"/></w:r>${r('c')}<w:r><w:br w:type="column"/></w:r>`);
    expect((await read(body, 'accepted')).body).toEqual([`a\nb${MARK.pageBreak}c${MARK.columnBreak}`]);
  });

  it('reads text inside hyperlinks and content controls', async () => {
    const body = p(`<w:hyperlink r:id="x">${r('link')}</w:hyperlink><w:sdt><w:sdtContent>${r(' control')}</w:sdtContent></w:sdt>`) + `<w:sdt><w:sdtContent>${p(r('block control'))}</w:sdtContent></w:sdt>`;
    expect((await read(body, 'accepted')).body).toEqual(['link control', 'block control']);
  });

  it('reads where a hyperlink points, so it cannot be silently repointed', async () => {
    const to = async (anchor: string): Promise<string[]> => readStories(await pkg(p(`<w:hyperlink w:anchor="${anchor}">${r('clause 7')}</w:hyperlink>`)), 'accepted').links;
    expect(await to('_Ref7')).toEqual(['"clause 7" links to bookmark _Ref7']);
    expect(await to('_Ref9')).not.toEqual(await to('_Ref7'));
  });
});

describe('accept all / reject all', () => {
  it('a replaced word: accepting keeps the new word, rejecting keeps the old', async () => {
    const body = p(`${r('with ')}${ins(r('exceptional'))}${del('reasonable')}${r(' care')}`);
    expect((await read(body, 'accepted')).body).toEqual(['with exceptional care']);
    expect((await read(body, 'rejected')).body).toEqual(['with reasonable care']);
  });

  it('an inserted paragraph disappears entirely when rejected', async () => {
    const body = p(r('One')) + p(mark('ins') + ins(r('New'))) + p(r('Two'));
    expect((await read(body, 'accepted')).body).toEqual(['One', 'New', 'Two']);
    expect((await read(body, 'rejected')).body).toEqual(['One', 'Two']);
  });

  it('a deleted paragraph disappears entirely when accepted', async () => {
    const body = p(r('One')) + p(mark('del') + del('Old')) + p(r('Two'));
    expect((await read(body, 'accepted')).body).toEqual(['One', 'Two']);
    expect((await read(body, 'rejected')).body).toEqual(['One', 'Old', 'Two']);
  });

  it('a deleted paragraph mark alone joins two paragraphs when accepted', async () => {
    const body = p(mark('del') + r('First half, ')) + p(r('second half.'));
    expect((await read(body, 'accepted')).body).toEqual(['First half, second half.']);
    expect((await read(body, 'rejected')).body).toEqual(['First half, ', 'second half.']);
  });

  it('an inserted paragraph mark alone splits a paragraph when accepted', async () => {
    const body = p(mark('ins') + r('First half, ')) + p(r('second half.'));
    expect((await read(body, 'accepted')).body).toEqual(['First half, ', 'second half.']);
    expect((await read(body, 'rejected')).body).toEqual(['First half, second half.']);
  });

  it('a move: the clause is at its destination when accepted and at its origin when rejected', async () => {
    const from = p(`${mark('del')}<w:moveFromRangeStart w:id="5" w:name="m"/><w:moveFrom w:id="6">${r('Moved clause.')}</w:moveFrom><w:moveFromRangeEnd w:id="5"/>`);
    const to = p(`${mark('ins')}<w:moveToRangeStart w:id="7" w:name="m"/><w:moveTo w:id="8">${r('Moved clause.')}</w:moveTo><w:moveToRangeEnd w:id="7"/>`);
    const body = from + p(r('Kept.')) + to;
    expect((await read(body, 'accepted')).body).toEqual(['Kept.', 'Moved clause.']);
    expect((await read(body, 'rejected')).body).toEqual(['Moved clause.', 'Kept.']);
  });

  it('text left at the very end by a removed paragraph mark is never lost', async () => {
    const body = p(r('One')) + p(mark('del') + r('Tail'));
    expect((await read(body, 'accepted')).body).toEqual(['One', 'Tail']);
  });

  it('ordinary text inside a deletion (as in a deleted text box) counts as deleted', async () => {
    const body = p(`<w:del w:id="1">${r('plain inside deletion')}</w:del>${r('kept')}`);
    expect((await read(body, 'accepted')).body).toEqual(['kept']);
    expect((await read(body, 'rejected')).body).toEqual(['plain inside deletionkept']);
  });
});

describe('tables', () => {
  const cell = (inner: string, props = ''): string => `<w:tc>${props}${inner}</w:tc>`;
  const row = (cells: string, props = ''): string => `<w:tr>${props}${cells}</w:tr>`;

  it('reads cells in order, each paragraph separately', async () => {
    const body = `<w:tbl>${row(cell(p(r('A1'))) + cell(p(r('B1')) + p(r('B1 second'))))}${row(cell(p(r('A2'))) + cell(p('')))}</w:tbl>`;
    const { table: T, row: R, cell: C, tableEnd: E } = MARK;
    expect((await read(body, 'accepted')).body).toEqual([T, R, C, 'A1', C, 'B1', 'B1 second', R, C, 'A2', C, '', E]);
  });

  it('a table differs from the same text laid out as plain paragraphs, or in different rows or cells', async () => {
    const asTable = `<w:tbl>${row(cell(p(r('A'))) + cell(p(r('B'))))}${row(cell(p(r('C'))) + cell(p(r('D'))))}</w:tbl>`;
    const plain = p(r('A')) + p(r('B')) + p(r('C')) + p(r('D'));
    const oneRow = `<w:tbl>${row(cell(p(r('A'))) + cell(p(r('B'))) + cell(p(r('C'))) + cell(p(r('D'))))}</w:tbl>`;
    const shifted = `<w:tbl>${row(cell(p(r('A')) + p(r('B'))) + cell(p('')))}${row(cell(p(r('C'))) + cell(p(r('D'))))}</w:tbl>`;
    const readings = await Promise.all([asTable, plain, oneRow, shifted].map(async (b) => JSON.stringify((await read(b, 'accepted')).body)));
    expect(new Set(readings).size).toBe(4);
  });

  it('an inserted row vanishes when rejected; a deleted row vanishes when accepted', async () => {
    const inserted = row(cell(p(mark('ins') + ins(r('new')))), '<w:trPr><w:ins w:id="1"/></w:trPr>');
    const deleted = row(cell(p(mark('del') + del('old'))), '<w:trPr><w:del w:id="2"/></w:trPr>');
    const body = `<w:tbl>${row(cell(p(r('kept'))))}${inserted}${deleted}</w:tbl>`;
    const { table: T, row: R, cell: C, tableEnd: E } = MARK;
    expect((await read(body, 'accepted')).body).toEqual([T, R, C, 'kept', R, C, 'new', E]);
    expect((await read(body, 'rejected')).body).toEqual([T, R, C, 'kept', R, C, 'old', E]);
  });

  it('a row whose text is tracked but which is not itself tracked leaves an empty cell behind', async () => {
    const body = `<w:tbl>${row(cell(p(r('kept'))))}${row(cell(p(mark('ins') + ins(r('new')))))}</w:tbl>`;
    const { table: T, row: R, cell: C, tableEnd: E } = MARK;
    expect((await read(body, 'rejected')).body).toEqual([T, R, C, 'kept', R, C, '', E]);
  });

  it('an inserted or deleted cell follows the same rule', async () => {
    const body = `<w:tbl>${row(cell(p(r('kept'))) + cell(p(r('added')), '<w:tcPr><w:cellIns w:id="1"/></w:tcPr>') + cell(p(r('removed')), '<w:tcPr><w:cellDel w:id="2"/></w:tcPr>'))}</w:tbl>`;
    const { table: T, row: R, cell: C, tableEnd: E } = MARK;
    expect((await read(body, 'accepted')).body).toEqual([T, R, C, 'kept', C, 'added', E]);
    expect((await read(body, 'rejected')).body).toEqual([T, R, C, 'kept', C, 'removed', E]);
  });

  it('text never leaks from one cell into the next', async () => {
    const body = `<w:tbl>${row(cell(p(mark('del') + r('left'))) + cell(p(r('right'))))}</w:tbl>`;
    const { table: T, row: R, cell: C, tableEnd: E } = MARK;
    expect((await read(body, 'accepted')).body).toEqual([T, R, C, 'left', C, 'right', E]);
  });
});

describe('notes, headers and text boxes', () => {
  const footnotes = '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="7"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>Second note.</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:t>First note.</w:t></w:r></w:p></w:footnote>';

  it('reads footnotes in the order the text refers to them, whatever their ids', async () => {
    const body = p(`${r('A')}<w:r><w:footnoteReference w:id="3"/></w:r>${r('B')}<w:r><w:footnoteReference w:id="7"/></w:r>`);
    const stories = await read(body, 'accepted', { footnotes });
    expect(stories.body).toEqual([`A${MARK.footnote}B${MARK.footnote}`]);
    expect(stories['footnote/1']).toEqual(['First note.']);
    expect(stories['footnote/2']).toEqual(['Second note.']);
  });

  it('a footnote whose reference is deleted exists only when rejected', async () => {
    const body = p(`${r('A')}<w:del w:id="1"><w:r><w:footnoteReference w:id="3"/></w:r></w:del>`);
    expect(Object.keys(await read(body, 'accepted', { footnotes }))).toEqual(['body']);
    expect((await read(body, 'rejected', { footnotes }))['footnote/1']).toEqual(['First note.']);
  });

  it('reports a reference to a footnote that does not exist', async () => {
    const reading = readStories(await pkg(p(`${r('A')}<w:r><w:footnoteReference w:id="99"/></w:r>`), { footnotes }), 'accepted');
    expect(reading.problems.join(' ')).toContain('does not exist');
  });

  it('reads endnotes the same way', async () => {
    const body = p(`${r('A')}<w:r><w:endnoteReference w:id="2"/></w:r>`);
    const stories = await read(body, 'accepted', { endnotes: '<w:endnote w:id="2"><w:p><w:r><w:t>End.</w:t></w:r></w:p></w:endnote>' });
    expect(stories.body).toEqual([`A${MARK.endnote}`]);
    expect(stories['endnote/1']).toEqual(['End.']);
  });

  it('reads headers through the section that refers to them, applying tracked changes', async () => {
    const body = p(r('Body')) + '<w:sectPr><w:headerReference w:type="default" r:id="rHd"/></w:sectPr>';
    const header = p(`${r('Draft ')}${ins(r('2'))}${del('1')}`);
    expect((await read(body, 'accepted', { header }))['header/1/default']).toEqual(['Draft 2']);
    expect((await read(body, 'rejected', { header }))['header/1/default']).toEqual(['Draft 1']);
  });

  it('reads a text box as its own flow, and exactly once when Word stores it twice', async () => {
    const box = '<w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p><w:p><w:r><w:t>text</w:t></w:r></w:p></w:txbxContent>';
    const body = p(`${r('Host')}<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx>${box}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox>${box}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r>`);
    const stories = await read(body, 'accepted');
    expect(stories.body).toEqual([`Host${MARK.object}`]);
    expect(stories['body/text boxes']).toEqual([MARK.textBox, 'Boxed', 'text']);
  });

  it('keeps separate text boxes separate', async () => {
    const box = (...lines: string[]): string => `<w:r><w:pict><v:textbox><w:txbxContent>${lines.map((l) => p(r(l))).join('')}</w:txbxContent></v:textbox></w:pict></w:r>`;
    const a = (await read(p(box('A', 'B') + box('C')), 'accepted'))['body/text boxes'];
    const b = (await read(p(box('A') + box('B', 'C')), 'accepted'))['body/text boxes'];
    expect(a).toEqual([MARK.textBox, 'A', 'B', MARK.textBox, 'C']);
    expect(b).not.toEqual(a);
  });

  it('refuses alternative forms that differ in any branch, or only in which footnote they point to', async () => {
    const alt = (...branches: string[]): string => p(`<mc:AlternateContent>${branches.join('')}</mc:AlternateContent>`);
    const choice = (inner: string, req = 'wps'): string => `<mc:Choice Requires="${req}">${inner}</mc:Choice>`;
    const fallback = (inner: string): string => `<mc:Fallback>${inner}</mc:Fallback>`;
    const problems = async (body: string): Promise<string> => readStories(await pkg(body, { footnotes: '<w:footnote w:id="1"><w:p/></w:footnote><w:footnote w:id="2"><w:p/></w:footnote>' }), 'accepted').problems.join(' ');
    expect(await problems(alt(choice(r('same')), fallback(r('same'))))).toBe('');
    expect(await problems(alt(choice(r('same'), 'zz'), choice(r('other')), fallback(r('same'))))).toContain('alternative forms');
    const ref = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    expect(await problems(alt(choice(ref(1)), fallback(ref(2))))).toContain('alternative forms');
  });

  it('reads text printed in a footnote separator', async () => {
    const withText = '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:t>Smuggled sentence.</w:t></w:r></w:p></w:footnote>';
    const stories = await read(p(r('Body')), 'accepted', { footnotes: withText });
    expect(stories['footnote separator']).toEqual(['Smuggled sentence.']);
  });

  it('refuses a drawing stored in two forms whose text differs', async () => {
    const box = (text: string): string => `<w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent>`;
    const body = p(`<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx>${box('Pay in full')}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox>${box('Pay nothing')}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r>`);
    const reading = readStories(await pkg(body), 'accepted');
    expect(reading.problems.join(' ')).toContain('alternative forms');
  });

  it('refuses text wrapped in an element it does not know', async () => {
    const body = p(`<x:wrapper xmlns:x="urn:example:unknown">${r('maybe shown')}</x:wrapper>`);
    const reading = readStories(await pkg(body), 'accepted');
    expect(reading.problems.join(' ')).toContain('does not know');
    // ...and equally a footnote mark or a tab wrapped that way, which holds no text of its own.
    const mark = p(`<x:wrapper xmlns:x="urn:example:unknown"><w:r><w:tab/></w:r></x:wrapper>`);
    expect(readStories(await pkg(mark), 'accepted').problems.join(' ')).toContain('does not know');
  });

  it('accepts drawing settings it does not know that can hold no text, and still refuses unknown wrappers round drawing or equation text', async () => {
    // Found on real contracts (Stage 7, 18 of 161): Word writes "hidden fill" and "hidden line" settings on pictures and shapes.
    const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const A14 = 'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"';
    const settings = p(`${r('Before.')}<x:shape xmlns:x="urn:example:unknown" ${A} ${A14}><a14:hiddenFill><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a14:hiddenFill><a14:hiddenLine w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:miter lim="800000"/></a14:hiddenLine></x:shape>${r(' After.')}`);
    const reading = readStories(await pkg(settings), 'accepted');
    expect(reading.problems).toEqual([]);
    expect(reading.stories[0]!.paragraphs).toEqual(['Before. After.']);
    // Text in a drawing, an equation or a legacy text box, wrapped in something unknown, is still refused.
    for (const inner of [`<a:p ${A}><a:r><a:t>drawn words</a:t></a:r></a:p>`, '<m:r xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:t>x=1</m:t></m:r>', '<v:textbox xmlns:v="urn:schemas-microsoft-com:vml"/>']) {
      const wrapped = p(`<x:wrapper xmlns:x="urn:example:unknown">${inner}</x:wrapper>`);
      expect(readStories(await pkg(wrapped), 'accepted').problems.join(' '), inner).toContain('does not know');
    }
  });

  it('a drawing saved as shapes with an empty text box, and as a flat picture for older programs, reads the same either way', async () => {
    // Found on real contracts (Stage 7): a logo in a header, stored both ways. An empty text box shows no text.
    const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"';
    const WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"';
    const box = (content: string): string => `<w:drawing><wps:wsp ${WPS}><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx></wps:wsp></w:drawing>`;
    const both = (choice: string): string => p(`${r('Logo: ')}<w:r><mc:AlternateContent ${MC}><mc:Choice Requires="wps">${choice}</mc:Choice><mc:Fallback><w:drawing/></mc:Fallback></mc:AlternateContent></w:r>`);
    expect(readStories(await pkg(both(box('<w:p/><w:p/>'))), 'accepted').problems).toEqual([]);
    // A text box with words in it, absent from the other form, is still refused.
    expect(readStories(await pkg(both(box(p(r('Words only one form has'))))), 'accepted').problems.join(' ')).toContain('alternative forms whose text differs');
  });

  it('a shape type (a template for shapes) shows nothing, however many times a file defines it; an actual shape\'s text is read', async () => {
    // Found on a real contract (Stage 7): the same WordArt shape type defined twice in the upload, once in the output.
    const V = 'xmlns:v="urn:schemas-microsoft-com:vml"';
    const type = `<v:shapetype ${V} id="_x0000_t136"><v:textpath on="t" fitshape="t"/></v:shapetype>`;
    const shape = `<v:shape ${V} type="#_x0000_t136"><v:textpath string="DRAFT"/></v:shape>`;
    const read = async (pict: string): Promise<string[]> => readStories(await pkg(p(`<w:r><w:pict>${pict}</w:pict></w:r>`)), 'accepted').stories[0]!.paragraphs;
    expect(await read(type + type + shape)).toEqual(await read(type + shape));
    expect((await read(type + shape)).join('')).toContain('⟦shape text: DRAFT⟧');
    expect((await read(type + shape)).join('')).not.toContain('⟦shape text: ⟧');
  });

  it('refuses a document that pulls in another file', async () => {
    const reading = readStories(await pkg(p(r('Body')) + '<w:altChunk r:id="rId9"/>'), 'accepted');
    expect(reading.problems.join(' ')).toContain('another file');
  });

  it('reads watermark text and drawing text', async () => {
    const body = p(`<w:r><w:pict><v:shape><v:textpath string="CONFIDENTIAL"/></v:shape></w:pict></w:r>`);
    expect((await read(body, 'accepted')).body![0]).toContain('CONFIDENTIAL');
  });

  it('a picture or other object leaves a marker, so its removal is noticed', async () => {
    expect((await read(p(`${r('Logo: ')}<w:r><w:drawing/></w:r>`), 'accepted')).body).toEqual([`Logo: ${MARK.object}`]);
  });

  it('Item 2: resolves numStyleLink / styleLink numbering definitions in the Checker', async () => {
    const styles =
      `<w:style w:type="numbering" w:styleId="ClauseList"><w:name w:val="ClauseList"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>`;
    const numbering =
      `<w:abstractNum w:abstractNumId="10"><w:styleLink w:val="ClauseList"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>` +
      `<w:abstractNum w:abstractNumId="20"><w:numStyleLink w:val="ClauseList"/></w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="10"/></w:num>` +
      `<w:num w:numId="2"><w:abstractNumId w:val="20"/></w:num>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>${r('First')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>${r('Second')}</w:p>`;
    const reading = readStories(await pkg(body, { styles, numbering }), 'accepted');
    expect(reading.problems).toEqual([]);
    const nums = reading.stories[0]!.details.map((d) => d.number);
    expect(nums).toEqual(['1.', '2.']);
  });

  it('Item 17: inherits numId and ilvl separately across styles and direct numPr', async () => {
    const styles =
      `<w:style w:type="paragraph" w:styleId="ClauseL1"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="ClauseL2"><w:basedOn w:val="ClauseL1"/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr></w:style>`;
    const numbering =
      `<w:abstractNum w:abstractNumId="1">` +
      `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>` +
      `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>` +
      `</w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>`;
    const body =
      `<w:p><w:pPr><w:pStyle w:val="ClauseL1"/></w:pPr>${r('Parent')}</w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="ClauseL2"/></w:pPr>${r('ChildStyle')}</w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="ClauseL1"/><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr>${r('DirectIlvl')}</w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="ClauseL1"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr>${r('Suppressed')}</w:p>`;
    const reading = readStories(await pkg(body, { styles, numbering }), 'accepted');
    expect(reading.problems).toEqual([]);
    const nums = reading.stories[0]!.details.map((d) => d.number);
    expect(nums).toEqual(['1.', '1.1', '1.2', '']);
  });

  it('formats cross-level references to numFmt="none" as empty string instead of dropping the label', async () => {
    const numbering =
      `<w:abstractNum w:abstractNumId="2">` +
      `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>` +
      `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="none"/><w:lvlText w:val="%2"/></w:lvl>` +
      `<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%3%2."/></w:lvl>` +
      `</w:abstractNum>` +
      `<w:num w:numId="11"><w:abstractNumId w:val="2"/></w:num>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="11"/></w:numPr></w:pPr>${r('Definitions')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="11"/></w:numPr></w:pPr>${r('SuppressedLevel')}</w:p>`;
    const reading = readStories(await pkg(body, { numbering }), 'accepted');
    expect(reading.problems).toEqual([]);
    const nums = reading.stories[0]!.details.map((d) => d.number);
    expect(nums).toEqual(['1.', '']);
  });

  it('Follow-up 16: supports cardinalText, ordinalText, and ordinal numbering formats', async () => {
    const numbering =
      `<w:abstractNum w:abstractNumId="3">` +
      `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="cardinalText"/><w:lvlText w:val="ARTICLE %1"/></w:lvl>` +
      `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="ordinalText"/><w:lvlText w:val="%2 Schedule"/></w:lvl>` +
      `<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="ordinal"/><w:lvlText w:val="%3"/></w:lvl>` +
      `</w:abstractNum>` +
      `<w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>` +
      `<w:abstractNum w:abstractNumId="4">` +
      `<w:lvl w:ilvl="0"><w:start w:val="11"/><w:numFmt w:val="ordinal"/><w:lvlText w:val="%1"/></w:lvl>` +
      `<w:lvl w:ilvl="1"><w:start w:val="21"/><w:numFmt w:val="ordinalText"/><w:lvlText w:val="%2"/></w:lvl>` +
      `</w:abstractNum>` +
      `<w:num w:numId="4"><w:abstractNumId w:val="4"/></w:num>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>${r('Definitions')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr>${r('Pricing')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr></w:pPr>${r('Scope')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="3"/></w:numPr></w:pPr>${r('First')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="3"/></w:numPr></w:pPr>${r('Second')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="3"/></w:numPr></w:pPr>${r('Third')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr>${r('Eleventh')}</w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="4"/></w:numPr></w:pPr>${r('Twenty-First')}</w:p>`;
    const reading = readStories(await pkg(body, { numbering }), 'accepted');
    expect(reading.problems).toEqual([]);
    const nums = reading.stories[0]!.details.map((d) => d.number);
    expect(nums).toEqual([
      'ARTICLE One',
      'First Schedule',
      'Second Schedule',
      '1st',
      '2nd',
      '3rd',
      '11th',
      'Twenty-First',
    ]);
  });
});

