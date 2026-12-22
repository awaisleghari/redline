/**
 * PDFs for the tests of the changed-pages PDF, drawn directly (no converter needed).
 *
 * `buildRedlinePdf` draws a file shaped like the PDF of a redline: a cover page with a legend that shows each mark
 * as it is drawn, then pages of text, of which the test says which carry marks and of what kind.
 *
 * `extractOf` makes a changed-pages file by hand, with any pages and any line on its cover: for the deliberately
 * wrong files that the Checker must refuse (BROKEN_CHANGED_PAGES, below). It is written apart from the Producer's
 * cutting code, on purpose.
 */
import { PDFArray, PDFDict, PDFDocument, PDFName, PDFString, rgb, StandardFonts, type Color, type PDFFont, type PDFPage } from 'pdf-lib';
import type { CheckId } from '../../src/checker';

const hexColour = (hex: string): Color => rgb(parseInt(hex.slice(0, 2), 16) / 255, parseInt(hex.slice(2, 4), 16) / 255, parseInt(hex.slice(4, 6), 16) / 255);

export type Mark = 'inserted' | 'deleted' | 'moved' | 'shaded';

export interface PageSpec {
  /** Lines of ordinary text. */
  text: string[];
  /** Marks drawn on the page as a redline draws them: coloured text with a line under or through it, or shading. */
  marks?: Mark[];
  /** A line of the document's own text in the colour of a deletion, with no line through it (not a mark). */
  redText?: boolean;
  /** A picture, painted as a pattern, as OnlyOffice paints pictures (not a mark). */
  picture?: boolean;
  /** A mark drawn inside a piece of drawing that is kept apart and used by name (a form). */
  markInForm?: boolean;
  /** A line in a colour stated in a way the cutting code does not work out (four inks). */
  inkLine?: boolean;
  /** A link to another page of the file (its number from 1), and/or a link to the web. */
  linkToPage?: number;
  webLink?: boolean;
  /** Text that looks like drawing instructions, inside a picture written into the page (must not be read as drawing). */
  trickyInlinePicture?: boolean;
  /** A mark in the page's header: in the top margin (the pages are A4 with margins of 72 points), unless `y` puts it elsewhere. */
  header?: RunningMark;
  /** A mark in the page's footer: in the bottom margin. */
  footer?: RunningMark;
  /** The page's number, printed in the footer beside any mark there. */
  pageNumber?: boolean;
  /** A mark drawn inside a form that sets no colour of its own: the colour is the one the page was drawing in. */
  markInFormInheritingColour?: boolean;
}

export interface RunningMark {
  mark: Mark;
  /** The words the mark is drawn on. */
  label: string;
  /** Where its baseline is, in points from the foot of the page (800 for a header, 40 for a footer, when left out). */
  y?: number;
}

export interface RedlineColours {
  inserted: string;
  deleted: string;
}
export const STANDARD: RedlineColours = { inserted: '0000FF', deleted: 'FF0000' };
export const ALTERNATIVE: RedlineColours = { inserted: 'AA00AA', deleted: 'C55A11' };
const MOVED = '008000';
const SHADE = 'FFF2CC';

const A4: [number, number] = [595.3, 841.9];

function drawMark(page: PDFPage, font: PDFFont, mark: Mark, y: number, colours: RedlineColours, label: string, x = 72): void {
  const width = font.widthOfTextAtSize(label, 11);
  if (mark === 'shaded') {
    page.drawRectangle({ x, y: y - 3, width, height: 14, color: hexColour(SHADE) });
    page.drawText(label, { x, y, size: 11, font, color: rgb(0, 0, 0) });
    return;
  }
  const colour = hexColour(mark === 'inserted' ? colours.inserted : mark === 'deleted' ? colours.deleted : MOVED);
  page.drawText(label, { x, y, size: 11, font, color: colour });
  page.drawLine({ start: { x, y: mark === 'deleted' ? y + 3.5 : y - 1.5 }, end: { x: x + width, y: mark === 'deleted' ? y + 3.5 : y - 1.5 }, thickness: 0.6, color: colour });
}

/** A PDF shaped like the PDF of a redline. `pages` are the pages after the cover page. */
export async function buildRedlinePdf(pages: PageSpec[], colours: RedlineColours = STANDARD, coverTitle = 'Comparison of documents', onCover?: (cover: PDFPage) => void): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.TimesRoman);
  const cover = doc.addPage(A4);
  cover.drawText(coverTitle, { x: 72, y: 760, size: 16, font });
  ['Original: original.docx', 'Modified: modified.docx', 'Compared: 7 December 2026 at 12:00 (UTC+00:00)', 'Legend'].forEach((line, i) => cover.drawText(line, { x: 72, y: 730 - 16 * i, size: 11, font }));
  drawMark(cover, font, 'inserted', 662, colours, 'Inserted text');
  drawMark(cover, font, 'deleted', 646, colours, 'Deleted text');
  drawMark(cover, font, 'moved', 630, colours, 'Text moved from here');
  drawMark(cover, font, 'shaded', 614, colours, 'Text whose formatting changed');
  ['Changes', 'Insertions: 3', 'Deletions: 2'].forEach((line, i) => cover.drawText(line, { x: 72, y: 590 - 16 * i, size: 11, font }));

  onCover?.(cover);

  const made: PDFPage[] = [cover];
  pages.forEach((spec, index) => {
    const page = doc.addPage(A4);
    made.push(page);
    let y = 760;
    for (const line of [`Page ${index + 2} of the redline.`, ...spec.text]) {
      page.drawText(line, { x: 72, y, size: 11, font });
      y -= 16;
    }
    for (const mark of spec.marks ?? []) {
      drawMark(page, font, mark, y, colours, `A change of the kind "${mark}" on page ${index + 2}`);
      y -= 16;
    }
    if (spec.redText) {
      page.drawText('The form prints this note in red, and it is no change.', { x: 72, y, size: 11, font, color: hexColour(colours.deleted) });
      y -= 16;
    }
    if (spec.picture) {
      // A small picture used as the paint of a rectangle.
      const cell = doc.context.stream('0.9 0.1 0.1 rg 0 0 4 4 re f', { Type: 'Pattern', PatternType: 1, PaintType: 1, TilingType: 1, BBox: [0, 0, 4, 4], XStep: 4, YStep: 4, Resources: {} });
      const name = `Pic${index}`;
      const resources = page.node.Resources()!;
      const patterns = resources.lookupMaybe(PDFName.of('Pattern'), PDFDict) ?? doc.context.obj({});
      patterns.set(PDFName.of(name), doc.context.register(cell));
      resources.set(PDFName.of('Pattern'), patterns);
      page.node.addContentStream(doc.context.register(doc.context.stream(`q /Pattern cs /${name} scn 300 500 120 80 re f Q`)));
    }
    if (spec.markInForm) {
      const [r, g, b] = [0, 2, 4].map((i) => (parseInt(colours.inserted.slice(i, i + 2), 16) / 255).toFixed(5));
      const form = doc.context.stream(`${r} ${g} ${b} RG 0.6 w 0 0 m 150 0 l S`, { Type: 'XObject', Subtype: 'Form', BBox: [0, -2, 150, 2], Resources: {} });
      const resources = page.node.Resources()!;
      const xObjects = resources.lookupMaybe(PDFName.of('XObject'), PDFDict) ?? doc.context.obj({});
      xObjects.set(PDFName.of(`Fm${index}`), doc.context.register(form));
      resources.set(PDFName.of('XObject'), xObjects);
      page.node.addContentStream(doc.context.register(doc.context.stream(`q 1 0 0 1 72 ${y} cm /Fm${index} Do Q`)));
      y -= 16;
    }
    if (spec.header) {
      page.drawText('Master Services Agreement, draft of ', { x: 72, y: spec.header.y ?? 800, size: 11, font });
      drawMark(page, font, spec.header.mark, spec.header.y ?? 800, colours, spec.header.label, 260);
    }
    if (spec.footer) drawMark(page, font, spec.footer.mark, spec.footer.y ?? 40, colours, spec.footer.label, 72);
    if (spec.pageNumber) page.drawText(`Page ${index + 2} of ${pages.length + 1}`, { x: 440, y: spec.footer?.y ?? 40, size: 11, font });
    if (spec.markInFormInheritingColour) {
      const [r, g, b] = [0, 2, 4].map((i) => (parseInt(colours.deleted.slice(i, i + 2), 16) / 255).toFixed(5));
      const form = doc.context.stream('0.6 w 0 0 m 150 0 l S', { Type: 'XObject', Subtype: 'Form', BBox: [0, -2, 150, 2], Resources: {} });
      const resources = page.node.Resources()!;
      const xObjects = resources.lookupMaybe(PDFName.of('XObject'), PDFDict) ?? doc.context.obj({});
      xObjects.set(PDFName.of(`In${index}`), doc.context.register(form));
      resources.set(PDFName.of('XObject'), xObjects);
      page.node.addContentStream(doc.context.register(doc.context.stream(`q ${r} ${g} ${b} RG 1 0 0 1 72 ${y} cm /In${index} Do Q`)));
      y -= 16;
    }
    if (spec.inkLine) page.node.addContentStream(doc.context.register(doc.context.stream(`q 0.2 0.6 0.1 0.3 K 1 w 72 ${y} m 300 ${y} l S Q`)));
    if (spec.trickyInlinePicture) {
      // The picture's data spells "1 0 0 RG 0 0 m 9 9 l S": were it read as drawing, the page would seem to hold a red line.
      page.node.addContentStream(doc.context.register(doc.context.stream('q 20 0 0 20 400 300 cm BI /W 24 /H 1 /CS /G /BPC 8 ID 1 0 0 RG 0 0 m 9 9 l S \nEI Q')));
    }
  });
  pages.forEach((spec, index) => {
    const page = made[index + 1]!;
    const links = [];
    if (spec.linkToPage) links.push(doc.context.register(doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [72, 700, 200, 716], Border: [0, 0, 0], Dest: [made[spec.linkToPage - 1]!.ref, 'Fit'] })));
    if (spec.webLink) links.push(doc.context.register(doc.context.obj({ Type: 'Annot', Subtype: 'Link', Rect: [72, 680, 200, 696], Border: [0, 0, 0], A: { Type: 'Action', S: 'URI', URI: PDFString.of('https://example.com/') } })));
    if (links.length > 0) page.node.set(PDFName.of('Annots'), doc.context.obj(links));
  });
  return doc.save();
}

/** How many annotations (links) each page of a PDF carries, and where each link leads ('web' or 'page'). */
export async function linksOf(pdf: Uint8Array): Promise<string[][]> {
  const doc = await PDFDocument.load(pdf);
  return doc.getPages().map((page) =>
    (page.node.Annots()?.asArray() ?? []).map((entry) => {
      const annotation = doc.context.lookup(entry, PDFDict);
      return annotation.has(PDFName.of('Dest')) || annotation.lookupMaybe(PDFName.of('A'), PDFDict)?.lookup(PDFName.of('S')) !== PDFName.of('URI') ? 'page' : 'web';
    }),
  );
}

/** How many page objects a PDF file holds in all, whether or not they are among the pages it shows. */
export async function pageObjectsIn(pdf: Uint8Array): Promise<number> {
  const doc = await PDFDocument.load(pdf);
  return doc.context.enumerateIndirectObjects().filter(([, object]) => object instanceof PDFDict && !(object instanceof PDFArray) && object.lookup(PDFName.of('Type')) === PDFName.of('Page')).length;
}

export interface CoverLine {
  text: string;
  /** A second line, set under the first. */
  secondLine?: string;
  x?: number;
  y?: number;
  size?: number;
  colour?: Color;
}

/**
 * A changed-pages file made by hand: the given pages of `full` (numbers from 1, in the order given), and the given
 * line on the first page (none when left out). `after` may change the file further before it is saved.
 */
export async function extractOf(full: Uint8Array, pages: number[], line?: CoverLine, after?: (doc: PDFDocument, font: PDFFont) => void | Promise<void>): Promise<Uint8Array> {
  const source = await PDFDocument.load(full);
  for (const page of source.getPages()) page.node.delete(PDFName.of('Annots'));
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(source, pages.map((n) => n - 1))) out.addPage(page);
  const font = await out.embedFont(StandardFonts.Helvetica);
  if (line) out.getPage(0).drawText(line.text, { x: line.x ?? 72, y: line.y ?? 520, size: line.size ?? 9, font, color: line.colour ?? rgb(0.25, 0.25, 0.25) });
  if (line?.secondLine) out.getPage(0).drawText(line.secondLine, { x: line.x ?? 72, y: (line.y ?? 520) - 12, size: line.size ?? 9, font, color: line.colour ?? rgb(0.25, 0.25, 0.25) });
  await after?.(out, font);
  return out.save();
}

/** The sentence that follows it when a page left out repeats a header's or footer's change (spelled out here by hand too). */
export const SHOWN_ONCE_LINE = 'A change in a header or footer is shown on the first page it appears on, not on every page.';

/** The sentence a true changed-pages file carries on its first page (spelled out here by hand, apart from both the Producer and the Checker). */
export const lineFor = (list: string, total: number): string => `Changed pages only: this file holds pages ${list} of the ${total} pages of the full redline.`;

/**
 * The full PDF the deliberately wrong files are cut from: a cover page and nine pages, with marks on pages 3, 4, 7
 * and 9 (one of each kind among them).
 */
export const BROKEN_SOURCE_PAGES: PageSpec[] = [
  { text: ['Nothing changed here.'] },
  { text: ['A clause.'], marks: ['inserted'] },
  { text: ['Another clause.'], marks: ['deleted', 'inserted'] },
  { text: ['Nothing changed here either.'], redText: true },
  { text: ['Boilerplate.'], picture: true },
  { text: ['A clause that moved.'], marks: ['moved'] },
  { text: ['More boilerplate.'] },
  { text: ['A clause whose formatting changed.'], marks: ['shaded'] },
  { text: ['The signature page.'] },
];
export const BROKEN_SOURCE_MARKED = [3, 4, 7, 9];
const TRUE_LINE = lineFor('1, 3, 4, 7, 9', 10);

export interface BrokenChangedPagesCase {
  id: string;
  description: string;
  /** Make the wrong file from the full PDF. */
  make: (full: Uint8Array) => Promise<Uint8Array>;
  /** 'changed-pages-kept' alone when the file is a true extract that leaves a changed page out; otherwise both (what a file holds cannot be vouched for when it is not a true extract). */
  caughtBy: CheckId[];
  /** Words the explanation must contain. */
  says: RegExp;
}

const BOTH: CheckId[] = ['changed-pages-kept', 'changed-pages-true'];
const KEPT: CheckId[] = ['changed-pages-kept'];

export const BROKEN_CHANGED_PAGES: BrokenChangedPagesCase[] = [
  // ----- a changed page is left out, and the file says truly what it holds -----
  { id: 'changed-page-left-out', description: 'A page with an insertion and a deletion is not in the file.', make: (full) => extractOf(full, [1, 3, 7, 9], { text: lineFor('1, 3, 7, 9', 10) }), caughtBy: KEPT, says: /Page 4 of the PDF holds a marked change and is not in the changed-pages PDF\./ },
  { id: 'last-changed-page-left-out', description: 'The last changed page (a formatting change, shown by shading alone) is not in the file.', make: (full) => extractOf(full, [1, 3, 4, 7], { text: lineFor('1, 3, 4, 7', 10) }), caughtBy: KEPT, says: /Page 9 of the PDF holds a marked change/ },
  { id: 'moved-page-left-out', description: 'The page with the moved clause is not in the file.', make: (full) => extractOf(full, [1, 3, 4, 9], { text: lineFor('1, 3, 4, 9', 10) }), caughtBy: KEPT, says: /Page 7 of the PDF holds a marked change/ },
  { id: 'only-the-cover', description: 'The file holds the cover page alone, though four pages are changed.', make: (full) => extractOf(full, [1], { text: 'Changed pages only: this file holds page 1 of the 10 pages of the full redline.' }), caughtBy: KEPT, says: /Page 3 of the PDF holds a marked change and is not in the changed-pages PDF \(nor are 3 other such pages\)\./ },
  { id: 'unchanged-pages-instead', description: 'The file holds as many pages as it should, but two of them are unchanged pages in place of changed ones.', make: (full) => extractOf(full, [1, 2, 3, 8, 9], { text: lineFor('1-3, 8, 9', 10) }), caughtBy: KEPT, says: /Page 4 of the PDF holds a marked change/ },

  // ----- the file does not say truly what it holds -----
  { id: 'line-names-pages-it-lacks', description: 'A changed page is left out, and the first page still lists it.', make: (full) => extractOf(full, [1, 3, 7, 9], { text: TRUE_LINE }), caughtBy: BOTH, says: /is not what it holds/ },
  { id: 'no-line', description: 'The first page does not say which pages the file holds.', make: (full) => extractOf(full, [1, 3, 4, 7, 9]), caughtBy: BOTH, says: /does not say which pages the file holds/ },
  { id: 'line-wrong-total', description: 'The first page says the full redline has fewer pages than it has.', make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: lineFor('1, 3, 4, 7, 9', 9) }), caughtBy: BOTH, says: /is not what it holds/ },
  { id: 'line-wrong-pages', description: 'The first page names other pages than the file holds.', make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: lineFor('1, 3-5, 9', 10) }), caughtBy: BOTH, says: /is not what it holds/ },
  { id: 'line-and-more', description: 'The first page carries the right line and further words.', make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE }, (doc, font) => doc.getPage(0).drawText('No other page is changed.', { x: 72, y: 480, size: 9, font })), caughtBy: BOTH, says: /or something else was added to the page/ },
  { id: 'line-in-white', description: 'The line is there, in white.', make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE, colour: rgb(1, 1, 1) }), caughtBy: BOTH, says: /not plainly legible/ },
  { id: 'line-tiny', description: 'The line is there, one point high.', make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE, size: 1 }), caughtBy: BOTH, says: /not plainly legible/ },
  { id: 'line-off-the-page', description: 'The line is drawn beyond the edge of the page.', make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE, x: 500 }), caughtBy: BOTH, says: /not plainly legible/ },
  { id: 'line-over-the-cover', description: "The line is printed over the cover page's own text.", make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE, y: 730 }), caughtBy: BOTH, says: /printed over the cover page's own text/ },

  // ----- a page of the file is not a page of the PDF, or not where it belongs -----
  { id: 'pages-out-of-order', description: 'Two pages have changed places.', make: (full) => extractOf(full, [1, 4, 3, 7, 9], { text: TRUE_LINE }), caughtBy: BOTH, says: /not in the order of the PDF/ },
  { id: 'page-twice', description: 'One page is in the file twice.', make: (full) => extractOf(full, [1, 3, 3, 4, 7, 9], { text: TRUE_LINE }), caughtBy: BOTH, says: /not in the order of the PDF \(or a page is there twice\)/ },
  {
    id: 'word-added-to-a-page',
    description: 'A word has been added to one of the pages.',
    make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE }, (doc, font) => doc.getPage(2).drawText('not', { x: 300, y: 400, size: 11, font })),
    caughtBy: BOTH,
    says: /A page of the changed-pages PDF is not a page of the PDF/,
  },
  {
    id: 'deletion-painted-over',
    description: 'A deletion on one of the pages is covered with a white box.',
    make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE }, (doc) => doc.getPage(2).drawRectangle({ x: 60, y: 690, width: 400, height: 60, color: rgb(1, 1, 1) })),
    caughtBy: BOTH,
    says: /is not a page of the PDF/,
  },
  {
    id: 'page-of-another-pdf',
    description: 'One page comes from a different PDF.',
    make: async (full) => {
      const other = await buildRedlinePdf([{ text: ['A clause from some other contract.'], marks: ['inserted'] }]);
      return extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE }, async (doc) => {
        const [foreign] = await doc.copyPages(await PDFDocument.load(other), [1]);
        doc.removePage(3);
        doc.insertPage(3, foreign!);
      });
    },
    caughtBy: BOTH,
    says: /is not a page of the PDF/,
  },
  {
    id: 'page-resized',
    description: 'One page is cropped to half its height.',
    make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE }, (doc) => doc.getPage(1).setSize(595.3, 420)),
    caughtBy: BOTH,
    says: /is not a page of the PDF/,
  },
  {
    id: 'cover-of-another-pdf',
    description: 'The first page is the cover page of a different redline.',
    make: async (full) => {
      const other = await buildRedlinePdf([{ text: ['x'] }], STANDARD, 'Comparison of other documents');
      return extractOf(full, [1, 3, 4, 7, 9], undefined, async (doc, font) => {
        const [foreign] = await doc.copyPages(await PDFDocument.load(other), [0]);
        doc.removePage(0);
        doc.insertPage(0, foreign!);
        doc.getPage(0).drawText(TRUE_LINE, { x: 72, y: 520, size: 9, font, color: rgb(0.25, 0.25, 0.25) });
      });
    },
    caughtBy: BOTH,
    says: /is not the PDF's cover page/,
  },
  {
    id: 'cover-legend-altered',
    description: "The cover page's legend has lost the line that shows what a deletion looks like.",
    make: (full) => extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE }, (doc) => doc.getPage(0).drawRectangle({ x: 60, y: 640, width: 300, height: 16, color: rgb(1, 1, 1) })),
    caughtBy: BOTH,
    says: /is not the PDF's cover page/,
  },
  { id: 'cover-not-first', description: 'The file begins with a changed page, not with the cover page.', make: (full) => extractOf(full, [3, 4, 7, 9], { text: lineFor('3, 4, 7, 9', 10) }), caughtBy: BOTH, says: /is not the PDF's cover page|is not a page of the PDF|not in the order/ },

  // ----- not a PDF at all -----
  { id: 'not-a-pdf', description: 'The file is not a PDF.', make: async () => new TextEncoder().encode('This is not a PDF.'), caughtBy: BOTH, says: /The changed-pages PDF is not a PDF\./ },
  { id: 'cut-short', description: 'The file is a PDF cut off half-way.', make: async (full) => (await extractOf(full, [1, 3, 4, 7, 9], { text: TRUE_LINE })).slice(0, 700), caughtBy: BOTH, says: /The changed-pages PDF could not be (opened|read)\./ },
];
