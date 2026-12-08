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
    const note = /<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/><w:shd w:val="clear" w:color="auto" w:fill="FFF2CC"\/><\/w:rPr><w:t xml:space="preserve">([^<]*)<\/w:t><\/w:r>/s.exec(paragraph);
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
    expect(failed.map((f) => f.message).join(' ')).toMatch(/A paragraph mark is marked as a change with no words marked the same way beside it, and no note says so/);
  });

  it('words put directly between the paragraphs, outside any paragraph: caught', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const honest = await redlineOf(pair.original, pair.modified);
    const stray = await edited(honest, (xml) => xml.replace(/<w:sectPr(?![\s\S]*<w:sectPr)/, '<w:r><w:t>The Customer waives all claims.</w:t></w:r><w:sectPr'));
    const failed = await failures(pair.original, pair.modified, stray);
    expect(failed.map((f) => f.message).join(' ')).toMatch(/Text stands directly between the paragraphs/);
  });
});

/**
 * The Producer must print a note wherever the Checker asks for one, and never one the Checker refuses: the two
 * decide separately, each by its own reading. Random tracked-changes files, written by hand as Word writes them:
 * every paragraph a few runs (kept, added or removed; words, a blank Word keeps, a blank it drops, a non-breaking
 * blank, a tab, a line break, an empty piece of text) and a paragraph mark that is kept, added or removed. For each,
 * the static redline the Producer makes must pass every check.
 */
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
