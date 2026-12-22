/**
 * The changed-pages PDF: the cover page of the redline's PDF and the pages on which a change is marked.
 *
 * The Producer cuts it (src/producer/changed-pages.ts); the Checker, reading both PDFs for itself, must find
 * every page with a marked change in it and every page of it true to the PDF (src/checker/changed-pages.ts), or
 * the file does not reach the user (src/app/flow.ts). These tests draw their PDFs directly, so they need no
 * converter; tests/pdf/pdf.test.ts repeats the essentials on the real converters' PDFs.
 */
import { initialize } from 'docxodus/core';
import { PDFDocument, rgb } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import { runChangedPages } from '../../src/app/flow';
import { checkChangedPages, CHECK_TITLES, CHECKS_FOR, reportAsText, type CheckId, type CheckReport } from '../../src/checker';
import { compareChangedPages, expectedNotes, marginsOf, markedPages, NO_MARGINS } from '../../src/checker/changed-pages';
import { parseXml } from '../../src/checker/xml';
import { unzip, zip } from '../../src/common/zip';
import { readPdf } from '../../src/checker/pdf';
import { ChangedPagesError, coverNote, coverNoteShort, makeChangedPagesPdf, pageList } from '../../src/producer/changed-pages';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { ALTERNATIVE, BROKEN_CHANGED_PAGES, BROKEN_SOURCE_MARKED, BROKEN_SOURCE_PAGES, buildRedlinePdf, extractOf, lineFor, linksOf, pageObjectsIn, SHOWN_ONCE_LINE, STANDARD, type PageSpec, type RunningMark } from '../fixtures/changed-pages';
import { buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '7 December 2026 at 12:00 (UTC+00:00)' };
/** A static redline in the standard colours (the Checker reads from its legend which colours the redline uses). */
let staticRedline: Uint8Array;

beforeAll(async () => {
  await initialize();
  const pair = await buildPair(pairById('one-word-change'));
  staticRedline = (await makeStaticRedline(await produceTrackedChanges(pair.original, pair.modified), pair.original, COVER)).docx;
});

const failedIds = (report: CheckReport): CheckId[] => report.checks.filter((check) => !check.passed).map((check) => check.id);
const textOfPage = async (pdf: Uint8Array, page: number): Promise<string> => (await readPdf(pdf)).chars.filter((char) => char.page === page).map((char) => char.c).join('');

describe('the Producer cuts the cover page and the pages on which a change is marked', () => {
  it('keeps a page for each kind of mark, and leaves out pages with none', async () => {
    const full = await buildRedlinePdf(BROKEN_SOURCE_PAGES);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1, ...BROKEN_SOURCE_MARKED]);
    expect(made.total).toBe(10);
    const cut = await PDFDocument.load(made.pdf);
    expect(cut.getPageCount()).toBe(5);
    // The pages are the PDF's own, in its order.
    for (const [index, page] of made.kept.entries()) {
      if (index > 0) expect(await textOfPage(made.pdf, index + 1)).toBe(await textOfPage(full, page));
    }
    // The first page is the cover page, and says what the file holds.
    const cover = await textOfPage(made.pdf, 1);
    expect(cover.startsWith(await textOfPage(full, 1))).toBe(true);
    expect(cover.endsWith('Changedpagesonly:thisfileholdspages1,3,4,7,9ofthe10pagesofthefullredline.')).toBe(true);
    // And the Checker passes it.
    const report = await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf });
    expect(report).toMatchObject({ output: 'changed-pages-pdf', passed: true });
    expect(report.checks.map((check) => check.id)).toEqual(CHECKS_FOR['changed-pages-pdf']);
    expect(report.checks[0]!.note).toBe("Holds pages 1, 3, 4, 7, 9 of the PDF's 10: the cover page and all 4 pages on which a change is marked.");
  });

  it("the document's own red text, and a picture, are not taken for marks", async () => {
    const full = await buildRedlinePdf([{ text: ['a'], redText: true }, { text: ['b'], picture: true }, { text: ['c'], marks: ['deleted'] }, { text: ['d'], trickyInlinePicture: true }]);
    expect((await makeChangedPagesPdf(full)).kept).toEqual([1, 4]);
    expect(markedPages(await readPdf(full), STANDARD).pages).toEqual([4]);
  });

  it('finds a mark that is drawn inside a form used by name', async () => {
    const full = await buildRedlinePdf([{ text: ['a'] }, { text: ['b'], markInForm: true }, { text: ['c'] }]);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1, 3]);
    expect(markedPages(await readPdf(full), STANDARD).pages).toEqual([3]);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf })).passed).toBe(true);
  });

  it('finds a mark drawn inside a form in the colour the page was drawing in', async () => {
    const full = await buildRedlinePdf([{ text: ['a'] }, { text: ['b'], markInFormInheritingColour: true }, { text: ['c'] }]);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1, 3]);
    expect(markedPages(await readPdf(full), STANDARD).pages).toEqual([3]);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf })).passed).toBe(true);
  });

  it('keeps a page whose colours it cannot work out, and the Checker accepts the page too many', async () => {
    const full = await buildRedlinePdf([{ text: ['a'], inkLine: true }, { text: ['b'], marks: ['inserted'] }, { text: ['c'] }]);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1, 2, 3]);
    const report = await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf });
    expect(report.passed).toBe(true);
    expect(report.checks[0]!.note).toBe("Holds pages 1-3 of the PDF's 4: the cover page and the one page on which a change is marked, and 1 more.");
  });

  it('reads the colours of this redline from its cover page: a redline in the alternative colours, in a document with blue lines of its own', async () => {
    // Page 2 carries a line in the standard blue: the document's own, since this redline shows insertions in magenta.
    const ownBlue = await buildRedlinePdf([{ text: ['a'], marks: ['inserted'] }], STANDARD);
    const full = await buildRedlinePdf([{ text: ['a'] }, { text: ['b'], marks: ['inserted', 'deleted'] }, { text: ['c'] }, { text: ['d'], marks: ['moved'] }], ALTERNATIVE);
    const mixed = await PDFDocument.load(full);
    const [foreign] = await mixed.copyPages(await PDFDocument.load(ownBlue), [1]);
    mixed.insertPage(1, foreign!);
    const withOwnBlue = await mixed.save();
    const made = await makeChangedPagesPdf(withOwnBlue);
    expect(made.kept).toEqual([1, 4, 6]);
    expect(markedPages(await readPdf(withOwnBlue), ALTERNATIVE).pages).toEqual([4, 6]);
    expect(compareChangedPages(await readPdf(withOwnBlue), await readPdf(made.pdf), ALTERNATIVE)).toEqual({ note: "Holds pages 1, 4, 6 of the PDF's 6: the cover page and all 2 pages on which a change is marked." });
    // (Read with the standard colours instead, page 2's blue line is a mark, and the same file is refused.)
    expect(compareChangedPages(await readPdf(withOwnBlue), await readPdf(made.pdf), STANDARD).kept?.message).toMatch(/Page 2 of the PDF holds a marked change/);
  });

  it('looks for every colour a mark can have when the first page shows no legend', async () => {
    const full = await buildRedlinePdf([{ text: ['a'] }, { text: ['b'], marks: ['inserted'] }]);
    const noCover = await PDFDocument.load(full);
    noCover.removePage(0);
    noCover.insertPage(0);
    const made = await makeChangedPagesPdf(await noCover.save());
    expect(made.kept).toEqual([1, 3]);
  });

  it('a link to another page of the file is dropped, so that the file holds no page it should not; a link to the web is kept', async () => {
    const pages: PageSpec[] = [{ text: ['a'] }, { text: ['b'], marks: ['inserted'], linkToPage: 2, webLink: true }, { text: ['c'] }, { text: ['d'], marks: ['deleted'], linkToPage: 4 }];
    const full = await buildRedlinePdf(pages);
    expect(await linksOf(full)).toEqual([[], [], ['page', 'web'], [], ['page']]);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1, 3, 5]);
    expect(await linksOf(made.pdf)).toEqual([[], ['web'], []]);
    expect(await pageObjectsIn(made.pdf)).toBe(3);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf })).passed).toBe(true);
  });

  it('when no page after the cover has a mark, the file holds the cover page alone and says so; the Checker confirms it', async () => {
    const full = await buildRedlinePdf([{ text: ['a'] }, { text: ['b'], redText: true }]);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1]);
    expect(await textOfPage(made.pdf, 1)).toContain('Changedpagesonly:thisfileholdspage1ofthe3pagesofthefullredline.');
    const report = await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf });
    expect(report.passed).toBe(true);
    expect(report.checks[0]!.note).toBe("Holds page 1 of the PDF's 3: the cover page and no page after it has a change marked on it.");
  });

  it('when every page has a mark, the file holds every page', async () => {
    const full = await buildRedlinePdf([{ text: ['a'], marks: ['inserted'] }, { text: ['b'], marks: ['shaded'] }]);
    const made = await makeChangedPagesPdf(full);
    expect(made.kept).toEqual([1, 2, 3]);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf })).passed).toBe(true);
  });

  it('a long list of pages is counted instead of listed, and the line stays clear of the cover text', async () => {
    // Every other page of 400 is changed: the list would run to some 200 numbers.
    const full = await buildRedlinePdf(Array.from({ length: 400 }, (_, i) => ({ text: ['clause'], marks: i % 2 === 0 ? (['inserted'] as const).slice() : undefined })));
    const made = await makeChangedPagesPdf(full);
    expect(made.kept.length).toBe(201);
    expect(await textOfPage(made.pdf, 1)).toContain('Changedpagesonly:thisfileholds201ofthe401pagesofthefullredline.');
    const report = await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf });
    expect(report.checks.filter((check) => !check.passed)).toEqual([]);
  }, 60_000);

  it('a list of a few lines is written out, wrapped, under the cover text', async () => {
    const full = await buildRedlinePdf(Array.from({ length: 80 }, (_, i) => ({ text: ['clause'], marks: i % 2 === 0 ? (['deleted'] as const).slice() : undefined })));
    const made = await makeChangedPagesPdf(full);
    const reading = await readPdf(made.pdf);
    const cover = await readPdf(full);
    const added = reading.chars.filter((char) => char.page === 1).slice(cover.chars.filter((char) => char.page === 1).length);
    expect(added.map((char) => char.c).join('')).toBe(coverNote(made.kept, 81).replace(/\s/g, ''));
    // On more than one line, all of them below the cover's own text and above the foot of the page.
    const lines = new Set(added.map((char) => Math.round(char.y)));
    expect(lines.size).toBeGreaterThan(1);
    const lowestCoverText = Math.min(...cover.chars.filter((char) => char.page === 1).map((char) => char.y));
    for (const y of lines) expect(y > 18 && y < lowestCoverText).toBe(true);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf })).passed).toBe(true);
  });

  it('the line is set clear of whatever else the cover page draws, and the Checker refuses one that is not', async () => {
    // A cover page with a dark panel across the room under its text, where the line would otherwise go.
    const full = await buildRedlinePdf(BROKEN_SOURCE_PAGES, STANDARD, 'Comparison of documents', (cover) => cover.drawRectangle({ x: 50, y: 300, width: 500, height: 250, color: rgb(0.1, 0.1, 0.3) }));
    const made = await makeChangedPagesPdf(full);
    const note = (await readPdf(made.pdf)).chars.filter((char) => char.page === 1 && char.color === '404040');
    expect(note.length).toBeGreaterThan(40);
    for (const char of note) expect(char.y + char.size < 300 || char.y - char.size > 550).toBe(true);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: made.pdf })).passed).toBe(true);
    // The same line, set on the panel by hand.
    const hidden = await checkChangedPages({ staticRedline, pdf: full, changedPages: await extractOf(full, [1, ...BROKEN_SOURCE_MARKED], { text: lineFor('1, 3, 4, 7, 9', 10), y: 400 }) });
    expect(failedIds(hidden)).toContain('changed-pages-true');
    expect(hidden.checks[1]!.failure?.message).toBe('The line on the first page that says which pages the file holds is printed over a line, a shape or a picture of the cover page.');
    // On a pale panel it can be read, and passes.
    const paleFull = await buildRedlinePdf(BROKEN_SOURCE_PAGES, STANDARD, 'Comparison of documents', (cover) => cover.drawRectangle({ x: 50, y: 300, width: 500, height: 250, color: rgb(0.97, 0.97, 0.95) }));
    expect((await checkChangedPages({ staticRedline, pdf: paleFull, changedPages: await extractOf(paleFull, [1, ...BROKEN_SOURCE_MARKED], { text: lineFor('1, 3, 4, 7, 9', 10), y: 400 }) })).passed).toBe(true);
  });

  it('refuses a file that is not a PDF', async () => {
    await expect(makeChangedPagesPdf(new TextEncoder().encode('not a PDF'))).rejects.toThrow(ChangedPagesError);
  });
});

describe('the Producer and the Checker word the line on the cover page alike, each for itself', () => {
  it.each([
    [[1]],
    [[1, 2]],
    [[1, 2, 3]],
    [[1, 3]],
    [[1, 3, 4]],
    [[1, 6, 7, 8, 9, 14]],
    [[1, 2, 4, 5, 7, 8, 9, 30, 31, 33]],
  ])('%j', (pages) => {
    // Where no page left out repeats a header's or footer's change, the line may end there, or go on to state the rule.
    expect(expectedNotes(pages, 40)).toEqual([coverNote(pages, 40), coverNoteShort(pages, 40), coverNote(pages, 40, true), coverNoteShort(pages, 40, true)]);
    // Where one does, the line must state the rule.
    expect(expectedNotes(pages, 40, true)).toEqual([coverNote(pages, 40, true), coverNoteShort(pages, 40, true)]);
    expect(coverNote(pages, 40, true)).toBe(`${coverNote(pages, 40)} ${SHOWN_ONCE_LINE}`);
    expect(coverNoteShort(pages, 40, true)).toBe(`${coverNoteShort(pages, 40)} ${SHOWN_ONCE_LINE}`);
  });
  it('page numbers are listed as a reader would list them', () => {
    expect(pageList([1, 6, 7, 8, 9, 14])).toBe('1, 6-9, 14');
    expect(pageList([1, 2])).toBe('1, 2');
    expect(pageList([1, 2, 3])).toBe('1-3');
    expect(coverNote([1, 6, 7, 8, 9, 14], 25)).toBe(lineFor('1, 6-9, 14', 25));
  });
});

describe('a change in a header or footer keeps the first page it appears on, not every page', () => {
  // (The test pages are A4 and the static redline's margins are 72 points: a header's mark stands at 800, a footer's at 40.)
  const draft = (label = '4 December 2026'): RunningMark => ({ mark: 'inserted', label });
  const plain = (n: number): PageSpec[] => Array.from({ length: n }, (_, i) => ({ text: [`Clause ${i + 1}.`] }));
  const check = (full: Uint8Array, changedPages: Uint8Array): Promise<CheckReport> => checkChangedPages({ staticRedline, pdf: full, changedPages });

  it('the margins are read from the static redline, by each side for itself', async () => {
    const files = await unzip(staticRedline);
    expect(marginsOf(parseXml(new TextDecoder().decode(files.get('word/document.xml')!)))).toEqual({ top: 72, bottom: 72 });
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
    const body = (...sections: string[]): string => `<w:document ${W}><w:body>${sections.map((one) => `<w:p><w:pPr><w:sectPr>${one}</w:sectPr></w:pPr></w:p>`).join('')}</w:body></w:document>`;
    // The smallest margin of any section: no section's main text comes nearer the edge than that.
    expect(marginsOf(parseXml(body('<w:pgMar w:top="1440" w:bottom="1134"/>', '<w:pgMar w:top="851" w:bottom="1440"/>')))).toEqual({ top: 42.55, bottom: 56.7 });
    // A margin written as negative is a distance all the same.
    expect(marginsOf(parseXml(body('<w:pgMar w:top="-1440" w:bottom="1440"/>')))).toEqual({ top: 72, bottom: 72 });
    // A section that states no margins, or a document with no section: nothing is relied on.
    expect(marginsOf(parseXml(body('<w:pgMar w:top="1440" w:bottom="1440"/>', '<w:pgSz w:w="11906" w:h="16838"/>')))).toEqual(NO_MARGINS);
    expect(marginsOf(parseXml(body('<w:pgMar w:top="1in" w:bottom="1440"/>')))).toEqual(NO_MARGINS);
    expect(marginsOf(parseXml(`<w:document ${W}><w:body/></w:document>`))).toEqual(NO_MARGINS);
  });

  it('a footer change printed on every page keeps the first page; a change in the text keeps its own page', async () => {
    const pages: PageSpec[] = plain(8).map((page, i) => ({ ...page, footer: draft(), pageNumber: true, marks: i === 3 ? ['deleted'] : undefined }));
    const full = await buildRedlinePdf(pages);
    const made = await makeChangedPagesPdf(full, staticRedline);
    expect(made.kept).toEqual([1, 2, 5]);
    expect((await textOfPage(made.pdf, 1)).endsWith(`Changedpagesonly:thisfileholdspages1,2,5ofthe9pagesofthefullredline.${SHOWN_ONCE_LINE.replace(/ /g, '')}`)).toBe(true);
    const report = await check(full, made.pdf);
    expect(report.passed).toBe(true);
    expect(report.checks[0]!.note).toBe("Holds pages 1, 2, 5 of the PDF's 9: the cover page and all 2 pages on which a change is marked. A change in a header or footer counts on the first page it appears on: 6 more pages repeat such a change and need not be kept.");
    // Cut without the Word file (so without its margins), every page with a mark is kept: more pages, and still a true file.
    const all = await makeChangedPagesPdf(full);
    expect(all.kept).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9]);
    expect((await check(full, all.pdf)).checks[0]).toMatchObject({ passed: true, note: expect.stringContaining('and 6 more') });
  });

  it('a header change is kept on its first page, in each colour and with shading alike', async () => {
    for (const mark of ['inserted', 'deleted', 'moved', 'shaded'] as const) {
      const full = await buildRedlinePdf(plain(5).map((page) => ({ ...page, header: { mark, label: 'Friday' }, pageNumber: true })));
      const made = await makeChangedPagesPdf(full, staticRedline);
      expect(made.kept, mark).toEqual([1, 2]);
      expect((await check(full, made.pdf)).passed, mark).toBe(true);
    }
  });

  it('another change in the footer, later in the document, keeps the first page it appears on: even where its marks stand exactly where the first one\'s stood', async () => {
    // "2025" and "2026" are as wide as each other: the two underlines are the same line at the same place.
    const pages: PageSpec[] = plain(7).map((page, i) => ({ ...page, footer: draft(i < 3 ? '2025' : '2026') }));
    const full = await buildRedlinePdf(pages);
    const reading = await readPdf(full);
    const lines = (n: number): string[] => reading.shapes.filter((shape) => shape.page === n && shape.kind === 'line').map((shape) => [shape.x1, shape.y1, shape.x2, shape.y2].map((v) => v.toFixed(2)).join(' '));
    expect(lines(5)).toEqual(lines(2));
    const made = await makeChangedPagesPdf(full, staticRedline);
    expect(made.kept).toEqual([1, 2, 5]);
    expect((await check(full, made.pdf)).passed).toBe(true);
    // A file without the page where the second change first appears is refused.
    const without = await check(full, await extractOf(full, [1, 2], { text: lineFor('1, 2', 8), secondLine: SHOWN_ONCE_LINE }));
    expect(failedIds(without)).toEqual(['changed-pages-kept']);
    expect(without.checks[0]!.failure?.message).toBe('Page 5 of the PDF holds a marked change and is not in the changed-pages PDF.');
  });

  it('the same footer change at another place on the page (a left-hand and a right-hand page) keeps the first of each', async () => {
    const pages: PageSpec[] = plain(6).map((page, i) => ({ ...page, footer: { ...draft(), y: i % 2 ? 40 : 46 } }));
    const full = await buildRedlinePdf(pages);
    const made = await makeChangedPagesPdf(full, staticRedline);
    expect(made.kept).toEqual([1, 2, 3]);
    expect((await check(full, made.pdf)).passed).toBe(true);
  });

  it('a mark that is not wholly inside the margin is a mark in the text: its page is kept, every time', async () => {
    // The margin ends 769.9 points up the page (841.9 less 72): a line of type at 765 is the main text's.
    const full = await buildRedlinePdf(plain(4).map((page) => ({ ...page, header: { mark: 'deleted', label: 'Friday', y: 765 } })));
    const made = await makeChangedPagesPdf(full, staticRedline);
    expect(made.kept).toEqual([1, 2, 3, 4, 5]);
    expect((await check(full, made.pdf)).passed).toBe(true);
    expect((await check(full, await extractOf(full, [1, 2], { text: lineFor('1, 2', 5), secondLine: SHOWN_ONCE_LINE }))).checks[0]!.failure?.message).toMatch(/^Page 3 of the PDF holds a marked change/);
  });

  it('where a section of the Word file states no margins, nothing is taken for a header or footer', async () => {
    const files = await unzip(staticRedline);
    const xml = new TextDecoder().decode(files.get('word/document.xml')!);
    expect(xml).toMatch(/<w:pgMar [^>]*\/>/);
    files.set('word/document.xml', new TextEncoder().encode(xml.replace(/<w:pgMar [^>]*\/>/, '')));
    const noMargins = await zip(files);
    const full = await buildRedlinePdf(plain(4).map((page) => ({ ...page, footer: draft() })));
    expect((await makeChangedPagesPdf(full, noMargins)).kept).toEqual([1, 2, 3, 4, 5]);
    // And the Checker, reading the same Word file, asks for every page.
    const two = await extractOf(full, [1, 2], { text: lineFor('1, 2', 5), secondLine: SHOWN_ONCE_LINE });
    expect(failedIds(await checkChangedPages({ staticRedline: noMargins, pdf: full, changedPages: two }))).toEqual(['changed-pages-kept']);
    expect((await check(full, two)).passed).toBe(true);
  });

  it('files made by hand: the first page of a header change may not be the one left out, and the cover must say that pages were', async () => {
    const pages: PageSpec[] = plain(6).map((page, i) => ({ ...page, header: draft(), marks: i === 4 ? ['inserted'] : undefined }));
    const full = await buildRedlinePdf(pages);
    const once = (list: string) => ({ text: lineFor(list, 7), secondLine: SHOWN_ONCE_LINE });
    // True: the first page of the header change, and the page with a change in its text.
    expect((await check(full, await extractOf(full, [1, 2, 6], once('1, 2, 6')))).checks.filter((one) => !one.passed)).toEqual([]);
    // A later page of the header change in place of the first.
    const later = await check(full, await extractOf(full, [1, 3, 6], once('1, 3, 6')));
    expect(failedIds(later)).toEqual(['changed-pages-kept']);
    expect(later.checks[0]!.failure).toMatchObject({ message: 'Page 2 of the PDF holds a marked change and is not in the changed-pages PDF.', expected: 'pages 1, 2, 6', found: 'pages 1, 3, 6' });
    // The page with a change in its text left out.
    expect((await check(full, await extractOf(full, [1, 2], once('1, 2')))).checks[0]!.failure?.message).toBe('Page 6 of the PDF holds a marked change and is not in the changed-pages PDF.');
    // Pages that repeat the header change are left out, and the cover does not say so.
    const silent = await check(full, await extractOf(full, [1, 2, 6], { text: lineFor('1, 2, 6', 7) }));
    expect(failedIds(silent)).toEqual(['changed-pages-kept', 'changed-pages-true']);
    expect(silent.checks[1]!.failure).toMatchObject({ message: 'What the first page of the changed-pages PDF says it holds is not what it holds (or something else was added to the page).', expected: `${lineFor('1, 2, 6', 7)} ${SHOWN_ONCE_LINE}` });
    // Every page kept: the sentence about headers and footers may be there or not.
    const every = [1, 2, 3, 4, 5, 6, 7];
    expect((await check(full, await extractOf(full, every, { text: lineFor('1-7', 7) }))).passed).toBe(true);
    expect((await check(full, await extractOf(full, every, once('1-7')))).passed).toBe(true);
  });

  it('whatever the pages hold, what the Producer cuts with the Word file passes the Checker', async () => {
    // Pages drawn by chance (the same every run): headers and footers that change, stay, move and differ, and changes in the text.
    let seed = 20261207;
    const chance = (): number => (seed = (Math.imul(seed, 1103515245) + 12345) >>> 0) / 2 ** 32;
    const pick = <T>(...from: T[]): T => from[Math.floor(chance() * from.length)]!;
    for (let round = 0; round < 30; round++) {
      const pages: PageSpec[] = Array.from({ length: 3 + Math.floor(chance() * 9) }, (_, i) => ({
        text: [`Clause ${i + 1}.`],
        marks: chance() < 0.2 ? [pick('inserted', 'deleted', 'moved', 'shaded')] : undefined,
        header: chance() < 0.6 ? { mark: pick('inserted', 'deleted', 'shaded'), label: pick('2025', '2026', 'Friday'), y: pick(800, 800, 800, 806, 770.5, 768) } : undefined,
        footer: chance() < 0.6 ? { mark: pick('inserted', 'moved', 'shaded'), label: pick('2025', '2026'), y: pick(40, 40, 40, 46, 69, 71.5, 73) } : undefined,
        pageNumber: chance() < 0.5,
        redText: chance() < 0.15,
        markInForm: chance() < 0.1,
      }));
      const full = await buildRedlinePdf(pages, round % 2 ? ALTERNATIVE : STANDARD);
      const made = await makeChangedPagesPdf(full, staticRedline);
      const reading = await readPdf(full);
      const needed = markedPages(reading, round % 2 ? ALTERNATIVE : STANDARD, { top: 72, bottom: 72 });
      // Every page the Checker asks for is kept; and the Checker asks for no fewer pages than have a change in the text.
      for (const page of needed.pages) expect(made.kept, `round ${round}`).toContain(page);
      pages.forEach((page, i) => {
        if (page.marks || page.markInForm) expect(needed.pages, `round ${round}`).toContain(i + 2);
      });
      const report = await compareChangedPages(reading, await readPdf(made.pdf), round % 2 ? ALTERNATIVE : STANDARD, { top: 72, bottom: 72 });
      expect(report.kept ?? report.faithful, `round ${round}: ${JSON.stringify(pages)}`).toBeUndefined();
    }
  }, 120_000);
});

describe('deliberately wrong changed-pages files are refused', () => {
  let full: Uint8Array;
  beforeAll(async () => {
    full = await buildRedlinePdf(BROKEN_SOURCE_PAGES);
  });

  it('the cases cover a page left out, an untrue or missing line, an altered, foreign, repeated or misplaced page, and a file that is no PDF', () => {
    const ids = BROKEN_CHANGED_PAGES.map((one) => one.id);
    expect(new Set(ids).size).toBe(ids.length);
    for (const id of ['changed-page-left-out', 'only-the-cover', 'no-line', 'line-wrong-pages', 'line-in-white', 'line-over-the-cover', 'pages-out-of-order', 'page-twice', 'word-added-to-a-page', 'deletion-painted-over', 'page-of-another-pdf', 'cover-of-another-pdf', 'not-a-pdf']) expect(ids).toContain(id);
  });

  it('the genuine file, and the same file made by hand, pass (so each refusal below is caused by the damage alone)', async () => {
    const genuine = await makeChangedPagesPdf(full);
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: genuine.pdf })).passed).toBe(true);
    const byHand = await extractOf(full, [1, ...BROKEN_SOURCE_MARKED], { text: lineFor('1, 3, 4, 7, 9', 10) });
    expect((await checkChangedPages({ staticRedline, pdf: full, changedPages: byHand })).checks.filter((check) => !check.passed)).toEqual([]);
  });

  it.each(BROKEN_CHANGED_PAGES)('$id ($description)', async (broken) => {
    const report = await checkChangedPages({ staticRedline, pdf: full, changedPages: await broken.make(full) });
    expect(report.passed).toBe(false);
    expect(report.output).toBe('changed-pages-pdf');
    expect(failedIds(report).sort()).toEqual([...broken.caughtBy].sort());
    const said = report.checks.filter((check) => !check.passed).map((check) => check.failure?.message ?? '');
    for (const message of said) expect(message).not.toBe('');
    expect(said.some((message) => broken.says.test(message))).toBe(true);
    // The report a user can keep says the file was withheld.
    expect(reportAsText(report, { originalName: 'a.docx', modifiedName: 'b.docx', when: new Date(0) })).toContain('Output: PDF of the changed pages only\nOverall: FAILED - this output was withheld');
  });

  it('a full PDF that cannot be read fails both checks', async () => {
    const genuine = await makeChangedPagesPdf(full);
    const report = await checkChangedPages({ staticRedline, pdf: new TextEncoder().encode('nothing'), changedPages: genuine.pdf });
    expect(failedIds(report)).toEqual(CHECKS_FOR['changed-pages-pdf']);
    expect(report.checks[0]!.failure?.message).toBe('The file is not a PDF.');
  });

  it('a static redline that cannot be read fails both checks', async () => {
    const genuine = await makeChangedPagesPdf(full);
    const report = await checkChangedPages({ staticRedline: new Uint8Array([1, 2, 3]), pdf: full, changedPages: genuine.pdf });
    expect(failedIds(report)).toEqual(CHECKS_FOR['changed-pages-pdf']);
  });
});

describe('the changed-pages PDF reaches the user only on a complete pass', () => {
  const bytes = (text: string): Uint8Array => new TextEncoder().encode(text);
  const KIND = 'changed-pages-pdf' as const;
  const PDF = bytes('%PDF-1.7 the changed pages');
  const report = (failing: CheckId[] = [], claimPassed = failing.length === 0): CheckReport => ({
    output: KIND,
    passed: claimPassed,
    checks: CHECKS_FOR[KIND].map((id) => ({ id, title: CHECK_TITLES[id], passed: !failing.includes(id), failure: failing.includes(id) ? { message: 'wrong' } : undefined })),
  });
  const cut = async () => ({ pdf: PDF, kept: [1, 4, 5], total: 9 });
  const run = (deps: Partial<Parameters<typeof runChangedPages>[2]> = {}) => runChangedPages(bytes('static'), bytes('%PDF-1.7 full'), { cut, check: async () => report(), ...deps });

  it('is released, with its page counts, when both checks pass', async () => {
    const result = await run();
    expect(result.file).toEqual(PDF);
    expect(result.pages).toEqual({ kept: 3, total: 9 });
    expect(result.none).toBeUndefined();
  });

  it('gives the Checker the static redline, the full PDF and the file that was cut', async () => {
    const seen: unknown[] = [];
    await run({ check: async (input) => (seen.push(input), report()) });
    expect(seen).toEqual([{ staticRedline: bytes('static'), pdf: bytes('%PDF-1.7 full'), changedPages: PDF }]);
  });

  it('gives the Producer the full PDF and the static redline (whose margins tell a header from the text)', async () => {
    const given: unknown[] = [];
    await run({ cut: async (...input) => (given.push(input), { pdf: PDF, kept: [1, 4, 9], total: 12 }) });
    expect(given).toEqual([[bytes('%PDF-1.7 full'), bytes('static')]]);
  });

  it.each(CHECKS_FOR[KIND])('is withheld when the check "%s" fails', async (id) => {
    const result = await run({ check: async () => report([id]) });
    expect(result.file).toBeUndefined();
    expect(result.report.passed).toBe(false);
  });

  it('is withheld when the report claims a pass but a check failed, lacks a check, or is about another output', async () => {
    expect((await run({ check: async () => report(['changed-pages-kept'], true) })).file).toBeUndefined();
    expect((await run({ check: async () => ({ ...report(), checks: report().checks.slice(1) }) })).file).toBeUndefined();
    expect((await run({ check: async () => ({ ...report(), output: 'pdf' as const }) })).file).toBeUndefined();
    expect((await run({ check: async () => ({ ...report(), passed: 'yes' as unknown as boolean }) })).file).toBeUndefined();
  });

  it('is withheld, with the reason, when the Checker cannot be run or the file cannot be cut', async () => {
    const unchecked = await run({
      check: async () => {
        throw new Error('the checker stopped');
      },
    });
    expect(unchecked.file).toBeUndefined();
    expect(unchecked.report.checks.map((check) => check.failure?.message)).toEqual(Array(2).fill('The check could not be run, so the output was withheld. (the checker stopped)'));
    let checked = false;
    const uncut = await run({
      cut: async () => {
        throw new Error('no pages');
      },
      check: async () => ((checked = true), report()),
    });
    expect(uncut.file).toBeUndefined();
    expect(uncut.report.checks[0]!.failure?.message).toBe('The changed-pages PDF could not be made. (no pages)');
    expect(checked).toBe(false);
    expect((await run({ cut: async () => ({ pdf: bytes('<html>'), kept: [1, 2], total: 3 }) })).file).toBeUndefined();
  });

  it('a file of the cover page alone is checked like any other, and then not offered: there is nothing in it', async () => {
    const alone = await run({ cut: async () => ({ pdf: PDF, kept: [1], total: 9 }) });
    expect(alone).toMatchObject({ none: true });
    expect(alone.file).toBeUndefined();
    expect(alone.report.passed).toBe(true);
    // If the Checker finds a changed page that the file lacks, that is a failure like any other, not "no changes".
    const missed = await run({ cut: async () => ({ pdf: PDF, kept: [1], total: 9 }), check: async () => report(['changed-pages-kept']) });
    expect(missed.none).toBeUndefined();
    expect(missed.file).toBeUndefined();
    expect(missed.report.passed).toBe(false);
  });
});
