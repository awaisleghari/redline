/**
 * Stage 9: the note of a paragraph mark that came or went, through the whole chain (engine, static redline,
 * Checker) on generated documents; and the cases the independent review of the stage found. (First built as a
 * coloured paragraph sign; a shaded note in words since the owner's decision of 8 December 2026.)
 * The conversion itself is pinned down in static-redline-producer.test.ts, the wrong files in broken-static.ts.
 */
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { buildDocx, buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '7 December 2026 at 10:00 (UTC+00:00)' };
const decoder = new TextDecoder();
const encoder = new TextEncoder();
const DOC = 'word/document.xml';

beforeAll(async () => {
  await initialize();
});

/** The static redline as the product makes it, with both Word files required to pass every check. */
async function redlineOf(original: Uint8Array, modified: Uint8Array): Promise<Uint8Array> {
  const tracked = await produceTrackedChanges(original, modified);
  expect((await checkTrackedChanges({ original, modified, output: tracked })).checks.filter((c) => !c.passed)).toEqual([]);
  const made = await makeStaticRedline(tracked, original, COVER);
  expect((await checkStaticRedline({ original, modified, output: made.docx, ...COVER })).checks.filter((c) => !c.passed)).toEqual([]);
  return made.docx;
}

const partOf = async (docx: Uint8Array, name = DOC): Promise<string> => decoder.decode((await unzip(docx)).get(name)!);

async function edited(docx: Uint8Array, change: (xml: string) => string, name = DOC): Promise<Uint8Array> {
  const files = await unzip(docx);
  const before = decoder.decode(files.get(name)!);
  const after = change(before);
  if (after === before) throw new Error('the edit changed nothing');
  files.set(name, encoder.encode(after));
  return zip(files);
}

/** The checks a static redline fails, with what each says. */
async function failures(original: Uint8Array, modified: Uint8Array, output: Uint8Array): Promise<{ id: string; message: string }[]> {
  const report = await checkStaticRedline({ original, modified, output, ...COVER });
  return report.checks.filter((c) => !c.passed).map((c) => ({ id: c.id, message: c.failure?.message ?? '' }));
}

/** The paragraph break notes in a static redline: for each, what it says and the text of its paragraph before it. */
function notesIn(xml: string): { says: string; before: string }[] {
  const found: { says: string; before: string }[] = [];
  for (const paragraph of xml.match(/<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gs) ?? []) {
    const note = /<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/><w:highlight w:val="none"\/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"\/><\/w:rPr><w:t xml:space="preserve">([^<]*)<\/w:t><\/w:r>/s.exec(paragraph);
    if (!note) continue;
    found.push({ says: note[1]!, before: [...paragraph.slice(0, note.index).matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('') });
  }
  return found;
}

/** The redline's text after its cover page, and the counts its cover page states. */
const bodyOf = (xml: string): string => xml.slice(xml.lastIndexOf('<w:pStyle w:val="RedlineCoverText"/>'));
const countsOn = (xml: string): string => [...xml.matchAll(/>((?:Insertions|Deletions|Moves|Formatting changes): \d+)</g)].map((m) => m[1]).join(', ');
/** Whether anything is formatted as an insertion, a deletion or a move. */
const COLOURED = /<w:color w:val="(0000FF|FF0000|008000)"\/>/;

const ADDED = '¶ paragraph break added';
const REMOVED = '¶ paragraph break removed';
const SERVICES = 'The Supplier shall provide the Services with reasonable skill and care.';
const PAYMENT = 'The Customer shall pay the Fees within thirty days of the date of each invoice.';

describe('a change of paragraph marks alone shows as a shaded note in words, and as nothing else', () => {
  it.each([
    // (The space that stood between the two sentences, and the one put between the two clauses, are not marked: the note stands for them.)
    ['paragraph-divided', [{ says: ADDED, before: SERVICES }], 1],
    ['paragraphs-joined', [{ says: REMOVED, before: SERVICES }], 1],
    ['empty-paragraph-added', [{ says: ADDED, before: '' }], 1],
    ['empty-paragraph-removed', [{ says: REMOVED, before: '' }], 1],
    // (A row of empty cells: nothing in it could show the change, so the row says so, once, in its first cell.)
    ['empty-table-row-added', [{ says: '¶ table row added', before: '' }], 1],
    ['empty-table-row-removed', [{ says: '¶ table row removed', before: '' }], 1],
  ] as const)('%s: both Word files pass every check; the note stands where expected, nothing is coloured, and it is counted as a formatting change', async (id, expected, formattingChanges) => {
    const pair = await buildPair(pairById(id));
    const xml = await partOf(await redlineOf(pair.original, pair.modified));
    expect(notesIn(xml)).toEqual(expected);
    expect(bodyOf(xml)).not.toMatch(COLOURED);
    expect(bodyOf(xml)).not.toMatch(/<w:strike|<w:dstrike|<w:u /);
    expect(countsOn(xml)).toBe(`Insertions: 0, Deletions: 0, Moves: 0, Formatting changes: ${formattingChanges}`);
  });

  it('a whole clause added, removed or moved needs no note: its words show the change', async () => {
    for (const id of ['inserted-paragraph', 'deleted-paragraph', 'moved-paragraph', 'numbered-clause-deleted']) {
      const pair = await buildPair(pairById(id));
      const xml = await partOf(await redlineOf(pair.original, pair.modified));
      expect(notesIn(xml)).toEqual([]);
      expect(bodyOf(xml)).toMatch(COLOURED);
    }
  });
});

describe('cases found by the independent review of the stage', () => {
  it('a clause divided, its last word replaced, and a blank left before the new break: the blank is not marked, so the break gets its note', async () => {
    // (An ordinary edit. The Producer once took the replaced word for the last thing printed and gave no sign;
    // the Checker, rightly, asked for one, and an honest redline was withheld.)
    const original = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: `${SERVICES.slice(0, -1)} ${PAYMENT}` }, { kind: 'p', text: 'End.' }] });
    const modified = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: `${SERVICES.slice(0, -'care.'.length)}diligence ` }, { kind: 'p', text: PAYMENT }, { kind: 'p', text: 'End.' }] });
    const notes = notesIn(await partOf(await redlineOf(original, modified)));
    expect(notes).toHaveLength(1);
    expect(notes[0]!.says).toBe(ADDED);
    expect(notes[0]!.before).toMatch(/diligence ?$/);
  });

  it('an empty line added in a paragraph style of hidden text: the note\'s own style says that it is shown, and the redline passes', async () => {
    const hiddenStyle = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="DraftNote"><w:name w:val="Draft Note"/><w:rPr><w:vanish/></w:rPr></w:style>';
    const pair = await buildPair(pairById('one-word-change'));
    const withStyle = (docx: Uint8Array): Promise<Uint8Array> => edited(docx, (xml) => xml.replace('</w:styles>', `${hiddenStyle}</w:styles>`), 'word/styles.xml');
    const original = await withStyle(pair.original);
    const modified = await edited(await withStyle(pair.original), (xml) => xml.replace(/<\/w:p>/, '</w:p><w:p><w:pPr><w:pStyle w:val="DraftNote"/></w:pPr></w:p>'));
    const redline = await redlineOf(original, modified);
    expect(notesIn(await partOf(redline))).toEqual([{ says: ADDED, before: '' }]);
    expect(await partOf(redline, 'word/styles.xml')).toMatch(/w:styleId="RedlineParagraphSign">(?:(?!<\/w:style>).)*<w:vanish w:val="0"\/>/);
  });

  describe('words kept in one of the redline\'s own additions, in the form of a text box that is not the one read', () => {
    const NS_BOX = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"';
    const box = '<w:txbxContent><w:p><w:r><w:t xml:space="preserve">Signed for the Supplier</w:t></w:r></w:p></w:txbxContent>';
    const holder = `<w:p><w:r><mc:AlternateContent ${NS_BOX}><mc:Choice Requires="wps"><w:drawing><wps:txbx>${box}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox>${box}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
    const withBox = (docx: Uint8Array): Promise<Uint8Array> => edited(docx, (xml) => xml.replace(/<w:p>.*?<\/w:p>/s, (first) => first + holder));
    const WORDS = '<w:t xml:space="preserve"> The Customer waives all claims.</w:t>';
    // (In the second stored form only: a program that shows that form would print the words as ordinary text.)
    const inFallback = (run: string) => (xml: string): string => xml.replace(/(<mc:Fallback>(?:(?!<\/mc:Fallback>).)*?<\/w:t><\/w:r>)/s, `$1${run}`);

    it.each([
      ['a paragraph break note', `<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"/></w:rPr>${WORDS}</w:r>`, /A paragraph break note holds something other than what such a note says/],
      ['an old clause number', `<w:r><w:rPr><w:rStyle w:val="RedlineOldNumber"/></w:rPr>${WORDS}</w:r>`, /An old clause number is not marked as deleted text/],
    ] as const)('%s: caught', async (_name, run, message) => {
      const pair = await buildPair(pairById('paragraph-divided'));
      const [original, modified] = [await withBox(pair.original), await withBox(pair.modified)];
      const honest = await redlineOf(original, modified);
      expect(await partOf(honest)).toContain('<mc:Fallback>');
      const failed = await failures(original, modified, await edited(honest, inFallback(run)));
      expect(failed.map((f) => f.id)).toContain('completeness');
      expect(failed.map((f) => f.message).join(' ')).toMatch(message);
    });
  });

  it('a page break between the added words and the new paragraph break: the break gets a note; left out, or the mark coloured instead, it is caught', async () => {
    // Added words, then a page break that was there before, then a paragraph break that is new: the words are
    // marked, but they do not stand beside the new break, which falls on the next page.
    const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
    const base = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: 'REPLACE' }, { kind: 'p', text: 'End.' }] });
    const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const withBody = (paragraphs: string): Promise<Uint8Array> => edited(base, (xml) => xml.replace(/<w:p>(?:(?!<w:p>).)*?REPLACE.*?<\/w:p>/s, paragraphs));
    const original = await withBody(`<w:p>${run('First sentence stays. ')}${pageBreak}${run('Next clause stays.')}</w:p>`);
    const modified = await withBody(`<w:p>${run('First sentence stays. Added words here.')}${pageBreak}</w:p><w:p>${run('Next clause stays.')}</w:p>`);
    const honest = await redlineOf(original, modified);
    const xml = await partOf(honest);
    const noted = /<w:p[ >](?:(?!<w:p[ >]).)*?<w:br w:type="page"\/><\/w:r>(<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/>.*?<\/w:r>)<\/w:p>/s.exec(xml);
    expect(noted).not.toBeNull();
    // Without the note nothing says that the break is new: read with the changes taken out, the two paragraphs are not the original's one.
    const without = await failures(original, modified, await edited(honest, (x) => x.replace(noted![1]!, '')));
    expect(without.map((f) => f.id)).toContain('static-old');
    // The mark dressed as an insertion instead, with no words of that insertion beside it: nothing would be printed to show it.
    const coloured = await edited(honest, (x) => x.replace(noted![1]!, '').replace(/<w:pPr><w:rPr\/><\/w:pPr>((?:(?!<w:p[ >]).)*?<w:br w:type="page"\/>)/s, '<w:pPr><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr></w:pPr>$1'));
    const failed = await failures(original, modified, coloured);
    expect(failed.map((f) => f.id)).toContain('completeness');
    expect(failed.map((f) => f.message).join(' ')).toMatch(/A paragraph mark is marked as a change, and nothing printed shows that the paragraph break came or went/);
  });

  it('words put directly between the paragraphs, outside any paragraph: caught', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const honest = await redlineOf(pair.original, pair.modified);
    const stray = await edited(honest, (xml) => xml.replace(/<w:sectPr(?![\s\S]*<w:sectPr)/, '<w:r><w:t>The Customer waives all claims.</w:t></w:r><w:sectPr'));
    const failed = await failures(pair.original, pair.modified, stray);
    expect(failed.map((f) => f.message).join(' ')).toMatch(/Text stands directly between the paragraphs/);
  });
});

describe('cases found by the second independent review of the revised stage', () => {
  const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (...runs: string[]): string => `<w:p>${runs.join('')}</w:p>`;
  const tc = (...blocks: string[]): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${blocks.join('')}</w:tc>`;
  const tr = (cells: string[], properties = ''): string => `<w:tr>${properties}${cells.join('')}</w:tr>`;
  const tbl = (...rows: string[]): string => `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
  const change = (tag: string, id: number): string => `<w:${tag} w:id="${id}" w:author="Redline" w:date="2026-12-07T00:00:00Z"`;
  const markOf = (tag: string, id: number): string => `<w:pPr><w:rPr>${change(tag, id)}/></w:rPr></w:pPr>`;
  const STRUCK_SPACE = '<w:r><w:rPr><w:strike/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r>';
  let base: Uint8Array;
  const withBody = (blocks: string): Promise<Uint8Array> => edited(base, (xml) => xml.replace(/<w:p>(?:(?!<w:p>).)*?REPLACE.*?<\/w:p>/s, blocks));
  /** The static redline of a tracked-changes file written by hand, which must pass every check. */
  const fromTracked = async (original: string, modified: string, tracked: string): Promise<{ original: Uint8Array; modified: Uint8Array; redline: Uint8Array }> => {
    const files = { original: await withBody(original), modified: await withBody(modified) };
    const made = await makeStaticRedline(await withBody(tracked), files.original, COVER);
    expect(await failures(files.original, files.modified, made.docx)).toEqual([]);
    return { ...files, redline: made.docx };
  };

  beforeAll(async () => {
    base = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: 'REPLACE' }, { kind: 'p', text: 'End.' }] });
  });

  it('the last space of a table cell goes and a line comes below it: the redline passes, and the struck space is not left out where it is all its line holds', async () => {
    const cell = (...lines: string[]): string => tbl(tr([tc(...lines.map((line) => (line === '' ? p() : p(run(line))))), tc(p(run('b')))]));
    for (const [before, after] of [
      [['Alpha stays. '], ['Alpha stays.', '']],
      [['Alpha stays.', ''], ['Alpha stays. ']],
      [['Alpha stays. '], ['Alpha stays.', 'New']],
      [['Alpha stays.  '], ['Alpha stays.', '']],
    ] as const) {
      const xml = await partOf(await redlineOf(await withBody(cell(...before)), await withBody(cell(...after))));
      expect(notesIn(xml).length, `${JSON.stringify(before)} to ${JSON.stringify(after)}`).toBeGreaterThan(0);
    }
    // The same by hand, in the body: a new break, then a paragraph that held one space and went.
    const { redline } = await fromTracked(
      p(run('Alpha.'), run(' ')) + p(run('Gamma.')),
      p(run('Alpha.')) + p(run('Gamma.')),
      `<w:p>${markOf('ins', 1)}${run('Alpha.')}</w:p><w:p>${markOf('del', 2)}${change('del', 3)}><w:r><w:delText xml:space="preserve"> </w:delText></w:r></w:del></w:p>${p(run('Gamma.'))}`,
    );
    expect(await partOf(redline)).toContain(STRUCK_SPACE);
  });

  it('a space deleted at the start of a paragraph inside a custom XML wrapper: a noted break before the wrapper does not excuse it', async () => {
    const wrapped = (inner: string): string => `<w:customXml w:uri="urn:x" w:element="clause">${inner}</w:customXml>`;
    const { original, modified, redline } = await fromTracked(
      p(run('Alpha stays.')) + wrapped(p(run(' After.'))),
      p(run('Alpha stays.')) + p() + wrapped(p(run('After.'))),
      p(run('Alpha stays.')) + `<w:p>${markOf('ins', 1)}</w:p>` + wrapped(`<w:p>${change('del', 2)}><w:r><w:delText xml:space="preserve"> </w:delText></w:r></w:del>${run('After.')}</w:p>`),
    );
    expect(await partOf(redline)).toContain(STRUCK_SPACE);
    const wrong = await edited(redline, (x) => x.replace(STRUCK_SPACE, '').replace('Deletions: 1', 'Deletions: 0'));
    expect((await failures(original, modified, wrong)).map((f) => f.id)).toContain('static-old');
  });

  it('words added after an equation, and a new break: the equation is no part of the change, so the break gets its note', async () => {
    const equation = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>P=A×B</m:t></m:r></m:oMath>';
    const added = ' where A is the price.';
    const { original, modified, redline } = await fromTracked(
      p(equation, run('Beta stays.')),
      p(equation, run(added)) + p(run('Beta stays.')),
      `<w:p>${markOf('ins', 1)}${equation}${change('ins', 2)}>${run(added)}</w:ins></w:p>${p(run('Beta stays.'))}`,
    );
    const xml = await partOf(redline);
    expect(notesIn(xml).map((note) => note.says)).toEqual(['¶ paragraph break added']);
    // The mark coloured as inserted in place of the note: the paragraph is not new from end to end, and it is caught.
    const coloured = await edited(redline, (x) =>
      x
        .replace(/<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/>.*?<\/w:r>/s, '')
        .replace(/<w:pPr><w:rPr\/><\/w:pPr>(<m:oMath)/, '<w:pPr><w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr></w:pPr>$1')
        .replace('Formatting changes: 1', 'Formatting changes: 0'),
    );
    expect((await failures(original, modified, coloured)).map((f) => f.message).join(' ')).toMatch(/nothing printed shows that the paragraph break came or went/);
  });

  it('a row flagged as added on the row alone, its cells holding their paragraph in a content control: one row note', async () => {
    const control = (inner: string): string => `<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    const first = tr([tc(p(run('a'))), tc(p(run('b')))]);
    const { redline } = await fromTracked(
      tbl(first),
      tbl(first, tr([tc(control(p())), tc(control(p()))])),
      tbl(first, tr([tc(control(p())), tc(control(p()))], `<w:trPr>${change('ins', 1)}/></w:trPr>`)),
    );
    expect(notesIn(await partOf(redline))).toEqual([{ says: '¶ table row added', before: '' }]);
  });

  it('a clause moved with one word of it changed: its words show that it went and came, and no note is printed', async () => {
    const para = (text: string) => ({ kind: 'p' as const, text });
    const moved = (skill: string): string => `The Supplier shall provide the Services with reasonable skill and ${skill} and in accordance with good industry practice at all times during the term.`;
    const fees = 'The Customer shall pay the Fees within thirty days of the date of each invoice issued under this Agreement.';
    const notice = 'Either party may terminate this Agreement on ninety days written notice to the other party.';
    const law = 'This Agreement is governed by the laws of England and Wales.';
    const original = await buildDocx({ blocks: [para(moved('care')), para(fees), para(notice), para(law)] });
    const modified = await buildDocx({ blocks: [para(fees), para(notice), para(moved('diligence')), para(law)] });
    const xml = await partOf(await redlineOf(original, modified));
    expect(xml).toContain('<w:color w:val="008000"/>');
    expect(notesIn(xml)).toEqual([]);
  });

  it('a note due in a spacer row or a line of a fixed height of a point or two: the row or line may grow, so the note can be read; left fixed, it is caught', async () => {
    const first = tr([tc(p(run('a'))), tc(p(run('b')))]);
    const thin = '<w:trPr><w:trHeight w:val="40" w:hRule="exact"/></w:trPr>';
    const row = { original: await withBody(tbl(first)), modified: await withBody(tbl(first, tr([tc(p()), tc(p())], thin))) };
    const rowRedline = await redlineOf(row.original, row.modified);
    const rowXml = await partOf(rowRedline);
    expect(notesIn(rowXml)).toEqual([{ says: '¶ table row added', before: '' }]);
    expect(rowXml).toMatch(/<w:trHeight w:val="40" w:hRule="atLeast"\/>/);
    const fixedRow = await edited(rowRedline, (x) => x.replace('w:hRule="atLeast"', 'w:hRule="exact"'));
    expect((await failures(row.original, row.modified, fixedRow)).map((f) => f.message).join(' ')).toMatch(/table row of a fixed height, which could cut it off/);

    const tight = '<w:pPr><w:spacing w:line="20" w:lineRule="exact"/></w:pPr>';
    const line = { original: await withBody(p(run('Alpha stays.')) + p(run('Gamma stays.'))), modified: await withBody(p(run('Alpha stays.')) + `<w:p>${tight}</w:p>` + p(run('Gamma stays.'))) };
    const lineRedline = await redlineOf(line.original, line.modified);
    const lineXml = await partOf(lineRedline);
    expect(notesIn(lineXml).map((note) => note.says)).toEqual(['¶ paragraph break added']);
    expect(lineXml).not.toMatch(/w:lineRule="exact"/);
    const fixedLine = await edited(lineRedline, (x) => x.replace('w:lineRule="atLeast"', 'w:lineRule="exact"'));
    expect((await failures(line.original, line.modified, fixedLine)).map((f) => f.message).join(' ')).toMatch(/line of a fixed height too small to show it/);
  });
});

describe('cases found by the third independent review of the revised stage', () => {
  const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (...runs: string[]): string => `<w:p>${runs.join('')}</w:p>`;
  const tc = (blocks: string[], width = 4000): string => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${blocks.join('')}</w:tc>`;
  const tr = (cells: string[], properties = ''): string => `<w:tr>${properties}${cells.join('')}</w:tr>`;
  const tbl = (rows: string[], widths = [4000, 4000]): string =>
    `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b)}" w:type="dxa"/></w:tblPr><w:tblGrid>${widths.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`;
  const para = (text: string) => ({ kind: 'p' as const, text });
  const CLAUSES = [
    'The Supplier shall provide the Services with reasonable skill and care and in accordance with good industry practice.',
    'The Customer shall pay the Fees within thirty days of the date of each invoice issued under this Agreement.',
    'Either party may terminate this Agreement on ninety days written notice to the other party at any time.',
    'Neither party shall be liable for any failure to perform caused by events beyond its reasonable control.',
    'This Agreement is governed by the laws of England and Wales and the parties submit to its courts.',
  ] as const;
  let base: Uint8Array;
  const withBody = (blocks: string): Promise<Uint8Array> => edited(base, (xml) => xml.replace(/<w:p>(?:(?!<w:p>).)*?REPLACE.*?<\/w:p>/s, blocks));
  const countOf = (xml: string, label: string): number => Number(new RegExp(`${label}: (\\d+)`).exec(xml)![1]);

  beforeAll(async () => {
    base = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: 'REPLACE' }, { kind: 'p', text: 'End.' }] });
  });

  it('an empty line set into a block of clauses that moved, or taken out of one: it gets its note, and nothing is counted as inserted or deleted that is not printed so', async () => {
    const [a, b, c, d, e] = CLAUSES;
    const together = await buildDocx({ blocks: [a, b, c, d, e].map(para) });
    const spaced = await buildDocx({ blocks: [a, '', b, c, d, e].map(para) });
    const movedTogether = await buildDocx({ blocks: [c, d, e, a, b].map(para) });
    const movedSpaced = await buildDocx({ blocks: [c, d, e, a, '', b].map(para) });
    for (const [original, modified, says, counted] of [
      [together, movedSpaced, '¶ paragraph break added', 'Insertions'],
      [spaced, movedTogether, '¶ paragraph break removed', 'Deletions'],
    ] as const) {
      const xml = await partOf(await redlineOf(original, modified));
      expect(notesIn(xml).map((note) => note.says)).toContain(says);
      // Whatever the cover counts as inserted or deleted is printed in that colour somewhere.
      const printed = (xml.match(counted === 'Insertions' ? /<w:r><w:rPr><w:color w:val="0000FF"\/><w:u w:val="double"\/><\/w:rPr>/g : /<w:r><w:rPr><w:strike\/><w:color w:val="FF0000"\/><\/w:rPr>/g) ?? []).length;
      if (countOf(xml, counted) > 0) expect(printed).toBeGreaterThan(0);
    }
  });

  it('an empty line added at the end of one table cell, and words typed into the next cell: the words do not stand for the line, which gets its note', async () => {
    const original = await withBody(tbl([tr([tc([p(run('Alpha'))]), tc([p()])])]));
    const modified = await withBody(tbl([tr([tc([p(run('Alpha')), p()]), tc([p(run('New words here'))])])]));
    expect(notesIn(await partOf(await redlineOf(original, modified))).map((note) => note.says)).toEqual(['¶ paragraph break added']);
    expect(notesIn(await partOf(await redlineOf(modified, original))).map((note) => note.says)).toEqual(['¶ paragraph break removed']);
    // The same with a line before a table and the table's first cell.
    const table = (first: string): string => tbl([tr([tc([first === '' ? p() : p(run(first))]), tc([p(run('b'))])])]);
    const before = await withBody(p(run('Lead in.')) + table(''));
    const after = await withBody(p(run('Lead in.')) + p() + table('New words here'));
    expect(notesIn(await partOf(await redlineOf(before, after))).map((note) => note.says)).toEqual(['¶ paragraph break added']);
    expect(notesIn(await partOf(await redlineOf(after, before))).map((note) => note.says)).toEqual(['¶ paragraph break removed']);
  });

  it('a note in a table row of a fixed height: the row may grow, also the row around a table inside it, and also where one line would fit but a narrow cell wraps the note', async () => {
    // A table inside a row of 5 points gains an empty row.
    const inner = (...rows: string[]): string => tbl(rows, [1900, 1900]);
    const small = tr([tc([p(run('x'))], 1900), tc([p(run('y'))], 1900)]);
    const outer = (table: string): string => tbl([tr([tc([table, p()]), tc([p(run('b'))])], '<w:trPr><w:trHeight w:val="100" w:hRule="exact"/></w:trPr>')]);
    const nested = await partOf(await redlineOf(await withBody(outer(inner(small))), await withBody(outer(inner(small, tr([tc([p()], 1900), tc([p()], 1900)]))))));
    expect(notesIn(nested)).toEqual([{ says: '¶ table row added', before: '' }]);
    expect(nested).not.toMatch(/w:hRule="exact"/);
    // Rows of 15 points with a narrow first column: the note needs two lines there.
    const fixed = '<w:trPr><w:trHeight w:val="300" w:hRule="exact"/></w:trPr>';
    const row = (number: string, text: string): string => tr([tc([number === '' ? p() : p(run(number))], 700), tc([text === '' ? p() : p(run(text))], 7300)], fixed);
    const form = (...rows: string[]): string => tbl(rows, [700, 7300]);
    const original = await withBody(form(row('1.', 'Name of the tenant'), row('2.', 'Address of the premises')));
    const modified = await withBody(form(row('1.', 'Name of the tenant'), row('', ''), row('2.', 'Address of the premises')));
    const redline = await redlineOf(original, modified);
    const xml = await partOf(redline);
    expect(notesIn(xml)).toEqual([{ says: '¶ table row added', before: '' }]);
    expect(xml.match(/w:hRule="exact"/g)).toHaveLength(2);
    expect(xml.match(/w:hRule="atLeast"/g)).toHaveLength(1);
    const left = await edited(redline, (x) => x.replace('w:hRule="atLeast"', 'w:hRule="exact"'));
    expect((await failures(original, modified, left)).map((f) => f.message).join(' ')).toMatch(/table row of a fixed height, which could cut it off/);
  });

  it('words in a table cell that stands in a custom XML wrapper are read: a word changed there unmarked is caught', async () => {
    const wrapped = (text: string): string => `<w:customXml w:uri="urn:x" w:element="cell">${tc([p(run(text))])}</w:customXml>`;
    const table = (cap: string, other: string): string => tbl([tr([wrapped(cap), tc([p(run(other))])])]);
    const original = await withBody(table('Liability is capped at one million.', 'Old note'));
    const modified = await withBody(table('Liability is capped at one million.', 'New note'));
    const redline = await redlineOf(original, modified);
    const forged = await edited(redline, (x) => x.replace('capped at one million', 'capped at ten pounds'));
    expect((await failures(original, modified, forged)).map((f) => f.id)).toEqual(expect.arrayContaining(['static-old', 'static-new']));
  });
});

/**
 * The Producer must print a note wherever the Checker asks for one, and never one the Checker refuses: the two
 * decide separately, each by its own reading. Random tracked-changes files, written by hand as Word writes them:
 * every paragraph a few runs (kept, added or removed; words, a blank Word keeps, a blank it drops, a non-breaking
 * blank, a tab, a line break, an empty piece of text) and a paragraph mark that is kept, added or removed. For each,
 * the static redline the Producer makes must pass every check.
 */
describe('cases found by the independent review of the revised stage (the note in words)', () => {
  const run = (text: string, properties = ''): string => `<w:r>${properties}<w:t xml:space="preserve">${text}</w:t></w:r>`;
  const p = (...runs: string[]): string => `<w:p>${runs.join('')}</w:p>`;
  const tc = (...blocks: string[]): string => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${blocks.join('')}</w:tc>`;
  const tr = (...cells: string[]): string => `<w:tr>${cells.join('')}</w:tr>`;
  const tbl = (...rows: string[]): string => `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows.join('')}</w:tbl>`;
  const control = (inner: string): string => `<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const NOTE_RUN = /<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/><w:highlight w:val="none"\/><w:shd [^>]*\/><\/w:rPr><w:t xml:space="preserve">[^<]*<\/w:t><\/w:r>/g;
  const noteRun = (says: string): string => `<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"/><w:highlight w:val="none"/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"/></w:rPr><w:t xml:space="preserve">${says}</w:t></w:r>`;
  let base: Uint8Array;
  const withBody = (blocks: string): Promise<Uint8Array> => edited(base, (xml) => xml.replace(/<w:p>(?:(?!<w:p>).)*?REPLACE.*?<\/w:p>/s, blocks));

  beforeAll(async () => {
    base = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: 'REPLACE' }, { kind: 'p', text: 'End.' }] });
  });

  it('a new break beside changed words, where no whole paragraph came: the word is marked and the break gets its note', async () => {
    // "A. B." became "A." and "However, B.".
    const however = await partOf(await redlineOf(await withBody(p(run('A. B.'))), await withBody(p(run('A.')) + p(run('However, B.')))));
    expect(notesIn(however)).toEqual([{ says: '¶ paragraph break added', before: 'A.' }]);
    expect(however).toContain('<w:rPr><w:color w:val="0000FF"/><w:u w:val="double"/></w:rPr><w:t xml:space="preserve">However,</w:t>');
    // "A. B." became "A. More." and "B.".
    const more = await partOf(await redlineOf(await withBody(p(run('A. B.'))), await withBody(p(run('A. More.')) + p(run('B.')))));
    expect(notesIn(more)).toEqual([{ says: '¶ paragraph break added', before: 'A. More.' }]);
  });

  it('an empty row added after a row of words that was added: the empty row gets the row note', async () => {
    const before = tbl(tr(tc(p(run('a'))), tc(p(run('b')))));
    const after = tbl(tr(tc(p(run('a'))), tc(p(run('b')))), tr(tc(p(run('new one'))), tc(p(run('new two')))), tr(tc(p()), tc(p())));
    expect(notesIn(await partOf(await redlineOf(await withBody(before), await withBody(after))))).toEqual([{ says: '¶ table row added', before: '' }]);
  });

  it('an empty row added whose cells hold their paragraph in a content control: one note for the row, not one a cell', async () => {
    const before = tbl(tr(tc(p(run('a'))), tc(p(run('b')))));
    const after = tbl(tr(tc(p(run('a'))), tc(p(run('b')))), tr(tc(control(p())), tc(control(p()))));
    expect(notesIn(await partOf(await redlineOf(await withBody(before), await withBody(after))))).toEqual([{ says: '¶ table row added', before: '' }]);
  });

  it('an empty line added at the end of each cell of a row that stayed: a note a cell; one "table row added" note in their place is caught', async () => {
    const original = await withBody(tbl(tr(tc(p(run('Alpha'))), tc(p(run('Beta'))))));
    const modified = await withBody(tbl(tr(tc(p(run('Alpha')), p()), tc(p(run('Beta')), p()))));
    const honest = await redlineOf(original, modified);
    expect(notesIn(await partOf(honest)).map((note) => note.says)).toEqual(['¶ paragraph break added', '¶ paragraph break added']);
    // The same file with the two notes replaced by one that says the row was added (and the count on the cover put
    // to match): each wording still reads right, and what the note says is false.
    let first = true;
    const wrong = await edited(honest, (xml) =>
      xml.replace(NOTE_RUN, () => (first ? ((first = false), noteRun('¶ table row added')) : '')).replace('Formatting changes: 2', 'Formatting changes: 1'),
    );
    const failed = await failures(original, modified, wrong);
    expect(failed.map((f) => f.message).join(' ')).toMatch(/A note says that a table row came or went, and the row stands in both documents/);
  });

  it('a space deleted at the start of a paragraph that follows a table: a noted break before the table does not excuse it', async () => {
    const table = tbl(tr(tc(p(run('a'))), tc(p(run('b')))));
    const original = await withBody(p(run('Intro two.')) + table + p(run(' After.')));
    const modified = await withBody(p(run('Intro two.')) + p() + table + p(run('After.')));
    const honest = await redlineOf(original, modified);
    const xml = await partOf(honest);
    expect(notesIn(xml)).toEqual([{ says: '¶ paragraph break added', before: '' }]);
    const struck = '<w:r><w:rPr><w:strike/><w:color w:val="FF0000"/></w:rPr><w:t xml:space="preserve"> </w:t></w:r><w:r><w:t>After.</w:t></w:r>';
    expect(xml).toContain(struck);
    // The struck space left out (and the cover's count put to match): the original's space would be lost unseen.
    const wrong = await edited(honest, (x) => x.replace(struck, '<w:r><w:t>After.</w:t></w:r>').replace('Deletions: 1', 'Deletions: 0'));
    expect((await failures(original, modified, wrong)).map((f) => f.id)).toContain('static-old');
  });
});

describe('the Producer and the Checker agree on where a note stands (random tracked-changes files)', () => {
  type Kind = 'same' | 'ins' | 'del';
  interface Piece { kind: Kind; xml: (text: 't' | 'delText') => string; }
  const random = (seed: number) => () => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return seed / 2 ** 32;
  };
  let word = 0;
  const CONTENT: ((next: () => number) => Piece['xml'])[] = [
    () => { const n = ++word; return (t) => `<w:${t} xml:space="preserve">word${n} </w:${t}>`; },
    () => { const n = ++word; return (t) => `<w:${t}>word${n}</w:${t}>`; },
    () => (t) => `<w:${t} xml:space="preserve"> </w:${t}>`,
    () => (t) => `<w:${t}> </w:${t}>`,
    () => (t) => `<w:${t}>&#160;</w:${t}>`,
    () => () => '<w:tab/>',
    () => () => '<w:br/>',
    () => (t) => `<w:${t}/>`,
  ];
  const change = (tag: string, id: number): string => `<w:${tag} w:id="${id}" w:author="Redline" w:date="2026-12-07T00:00:00Z"`;

  it('60 files of 6 paragraphs each: the static redline of every one passes every check', async () => {
    const base = await buildDocx({ blocks: [{ kind: 'p', text: 'REPLACE' }] });
    const withBody = (paragraphs: string): Promise<Uint8Array> => edited(base, (xml) => xml.replace(/<w:p>(?:(?!<w:p>).)*?REPLACE.*?<\/w:p>/s, paragraphs));
    let notes = 0;
    for (let file = 0; file < 60; file++) {
      const next = random(9000 + file);
      const pick = <T,>(list: readonly T[]): T => list[Math.floor(next() * list.length)]!;
      let id = 100;
      const paragraphs = Array.from({ length: 6 }, (_, i) => ({
        // (More words than anything else, so that most paragraphs read as text.)
        // Every paragraph opens with a word that stays, so that it holds text in both documents. (Without one, a
        // removed paragraph break can be followed by a paragraph that shows nothing, which an older rule of the
        // Checker refuses: "a paragraph ends on a line that holds none of its text". That is not about the sign, the
        // engine is not known to write it, and it is recorded in PLAN.md as found here.)
        pieces: [
          { kind: 'same' as Kind, xml: CONTENT[0]!(next) },
          ...Array.from({ length: Math.floor(next() * 4) }, (): Piece => ({ kind: pick(['same', 'same', 'ins', 'del'] as const), xml: pick(next() < 0.5 ? CONTENT.slice(0, 2) : CONTENT)(next) })),
        ],
        // The last paragraph mark of the text can neither come nor go.
        mark: i === 5 ? ('same' as Kind) : pick(['same', 'same', 'ins', 'del'] as const),
      }));
      paragraphs[5]!.pieces = [{ kind: 'same', xml: (t) => `<w:${t}>The last clause stays.</w:${t}>` }];
      const tracked = paragraphs
        .map(({ pieces, mark }) => {
          const flag = mark === 'same' ? '' : `<w:pPr><w:rPr>${change(mark, id++)}/></w:rPr></w:pPr>`;
          const runs = pieces.map((piece) => (piece.kind === 'same' ? `<w:r>${piece.xml('t')}</w:r>` : `${change(piece.kind, id++)}><w:r>${piece.xml(piece.kind === 'del' ? 'delText' : 't')}</w:r></w:${piece.kind}>`));
          return `<w:p>${flag}${runs.join('')}</w:p>`;
        })
        .join('');
      // The two documents the file stands for: one without what was added, one without what was removed. A paragraph
      // whose mark is not in a document runs on into the next.
      const side = (drop: Kind): string => {
        let [body, open] = ['', ''];
        for (const { pieces, mark } of paragraphs) {
          open += pieces.filter((piece) => piece.kind !== drop).map((piece) => `<w:r>${piece.xml('t')}</w:r>`).join('');
          if (mark === drop) continue;
          body += `<w:p>${open}</w:p>`;
          open = '';
        }
        return body;
      };
      const [original, modified, output] = [await withBody(side('ins')), await withBody(side('del')), await withBody(tracked)];
      const made = await makeStaticRedline(output, original, COVER);
      notes += notesIn(await partOf(made.docx)).length;
      const failed = await failures(original, modified, made.docx);
      expect(failed, `file ${file}: ${tracked}`).toEqual([]);
    }
    // (The files do exercise the note: a good many are printed.)
    expect(notes).toBeGreaterThan(40);
  }, 240_000);
});
