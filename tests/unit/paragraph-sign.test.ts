/**
 * Stage 9: the sign of a paragraph mark that came or went, through the whole chain (engine, static redline,
 * Checker) on generated documents; and the cases the independent review of the stage found.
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

/** The signs in a static redline: for each, the change it is formatted as and the text of its paragraph before it. */
function signsIn(xml: string): { kind: string; before: string }[] {
  const found: { kind: string; before: string }[] = [];
  for (const paragraph of xml.match(/<w:p[ >](?:(?!<w:p[ >]).)*?<\/w:p>/gs) ?? []) {
    const sign = /<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/>(.*?)<\/w:rPr><w:t>¶<\/w:t><\/w:r>/s.exec(paragraph);
    if (!sign) continue;
    const kind = /<w:strike\/>/.test(sign[1]!) ? 'deleted' : /<w:u w:val="double"\/>/.test(sign[1]!) && /0000FF/.test(sign[1]!) ? 'inserted' : 'other';
    found.push({ kind, before: [...paragraph.slice(0, sign.index).matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('') });
  }
  return found;
}

const SERVICES = 'The Supplier shall provide the Services with reasonable skill and care.';
const PAYMENT = 'The Customer shall pay the Fees within thirty days of the date of each invoice.';

describe('a paragraph mark that came or went, with no word changed, shows as a sign', () => {
  it.each([
    ['paragraph-divided', [{ kind: 'inserted', before: SERVICES }]],
    ['paragraphs-joined', [{ kind: 'deleted', before: `${SERVICES} ` }]],
    ['empty-paragraph-added', [{ kind: 'inserted', before: '' }]],
    ['empty-paragraph-removed', [{ kind: 'deleted', before: '' }]],
    ['empty-table-row-added', [{ kind: 'inserted', before: '' }, { kind: 'inserted', before: '' }]],
  ] as const)('%s: both Word files pass every check, and the static redline carries exactly the signs expected', async (id, expected) => {
    const pair = await buildPair(pairById(id));
    expect(signsIn(await partOf(await redlineOf(pair.original, pair.modified)))).toEqual(expected);
  });

  it('a whole clause added, removed or moved needs no sign: its words show the change', async () => {
    for (const id of ['inserted-paragraph', 'deleted-paragraph', 'moved-paragraph', 'numbered-clause-deleted']) {
      const pair = await buildPair(pairById(id));
      expect(signsIn(await partOf(await redlineOf(pair.original, pair.modified)))).toEqual([]);
    }
  });
});

describe('cases found by the independent review of the stage', () => {
  it('a clause divided, its last word replaced, and a blank left before the new break: the blank is not marked, so the break gets its sign', async () => {
    // (An ordinary edit. The Producer once took the replaced word for the last thing printed and gave no sign;
    // the Checker, rightly, asked for one, and an honest redline was withheld.)
    const original = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: `${SERVICES.slice(0, -1)} ${PAYMENT}` }, { kind: 'p', text: 'End.' }] });
    const modified = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: `${SERVICES.slice(0, -'care.'.length)}diligence ` }, { kind: 'p', text: PAYMENT }, { kind: 'p', text: 'End.' }] });
    const signs = signsIn(await partOf(await redlineOf(original, modified)));
    expect(signs).toHaveLength(1);
    expect(signs[0]!.kind).toBe('inserted');
    expect(signs[0]!.before).toMatch(/diligence ?$/);
  });

  it('an empty line added in a paragraph style of hidden text: the sign says that it is shown, and the redline passes', async () => {
    const hiddenStyle = '<w:style w:type="paragraph" w:customStyle="1" w:styleId="DraftNote"><w:name w:val="Draft Note"/><w:rPr><w:vanish/></w:rPr></w:style>';
    const pair = await buildPair(pairById('one-word-change'));
    const withStyle = (docx: Uint8Array): Promise<Uint8Array> => edited(docx, (xml) => xml.replace('</w:styles>', `${hiddenStyle}</w:styles>`), 'word/styles.xml');
    const original = await withStyle(pair.original);
    const modified = await edited(await withStyle(pair.original), (xml) => xml.replace(/<\/w:p>/, '</w:p><w:p><w:pPr><w:pStyle w:val="DraftNote"/></w:pPr></w:p>'));
    const xml = await partOf(await redlineOf(original, modified));
    expect(signsIn(xml)).toEqual([{ kind: 'inserted', before: '' }]);
    expect(xml).toMatch(/<w:rStyle w:val="RedlineParagraphSign"\/><w:vanish w:val="0"\/>/);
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
      ['a paragraph sign', `<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"/></w:rPr>${WORDS}</w:r>`, /A paragraph sign/],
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

  it('a sign left out where a page break stands between the added words and the new paragraph break: caught', async () => {
    // Added words, then a page break that was there before, then a paragraph break that is new: the words are
    // marked, but they are not what the paragraph prints last, and the new break falls on the next page.
    const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
    const base = await buildDocx({ blocks: [{ kind: 'p', text: 'Intro.' }, { kind: 'p', text: 'REPLACE' }, { kind: 'p', text: 'End.' }] });
    const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
    const withBody = (paragraphs: string): Promise<Uint8Array> => edited(base, (xml) => xml.replace(/<w:p>(?:(?!<w:p>).)*?REPLACE.*?<\/w:p>/s, paragraphs));
    const original = await withBody(`<w:p>${run('First sentence stays. ')}${pageBreak}${run('Next clause stays.')}</w:p>`);
    const modified = await withBody(`<w:p>${run('First sentence stays. Added words here.')}${pageBreak}</w:p><w:p>${run('Next clause stays.')}</w:p>`);
    const honest = await redlineOf(original, modified);
    const xml = await partOf(honest);
    const signed = /<w:p[ >](?:(?!<w:p[ >]).)*?<w:br w:type="page"\/><\/w:r>(<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/>.*?<\/w:r>)<\/w:p>/s.exec(xml);
    expect(signed).not.toBeNull();
    const failed = await failures(original, modified, await edited(honest, (x) => x.replace(signed![1]!, '')));
    expect(failed.map((f) => f.id)).toEqual(['completeness']);
    expect(failed[0]!.message).toMatch(/A paragraph mark is marked as a change, with no text marked the same way before it and no paragraph sign/);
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
 * The Producer must print a sign wherever the Checker asks for one, and never one the Checker refuses: the two
 * decide separately, each by its own reading. Random tracked-changes files, written by hand as Word writes them:
 * every paragraph a few runs (kept, added or removed; words, a blank Word keeps, a blank it drops, a non-breaking
 * blank, a tab, a line break, an empty piece of text) and a paragraph mark that is kept, added or removed. For each,
 * the static redline the Producer makes must pass every check.
 */
describe('the Producer and the Checker agree on where a sign stands (random tracked-changes files)', () => {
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
    let signs = 0;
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
      signs += signsIn(await partOf(made.docx)).length;
      const failed = await failures(original, modified, made.docx);
      expect(failed, `file ${file}: ${tracked}`).toEqual([]);
    }
    // (The files do exercise the sign: a good many are printed.)
    expect(signs).toBeGreaterThan(60);
  }, 240_000);
});
