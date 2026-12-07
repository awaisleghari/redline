/**
 * The Checker's check of the changed-pages PDF: the file that is meant to hold the cover page of the redline's
 * PDF and, after it, every page that holds a marked change.
 *
 * The Checker reads both PDFs for itself (with PDF.js; it shares nothing with the code that cut the file) and
 * asks two things.
 *
 * 1. Is every changed page there? It finds for itself the pages of the full PDF on which a mark is drawn: a line
 *    or a filled shape in the colour of inserted, deleted or moved text (the stroke of an underline or of a
 *    strikethrough), or in the shading of a formatting change. Each of them must be in the changed-pages PDF.
 *
 * 2. Is the file true? Each of its pages must be a page of the full PDF, drawing exactly the same characters,
 *    lines, shapes and pictures in the same places and colours, and the pages must follow in the full PDF's
 *    order. Its first page must be the full PDF's cover page with one thing added: a line, plainly legible and
 *    clear of the cover's text, that says truly which pages of how many the file holds.
 *
 * What this cannot see: a change that draws no mark on its page (an inserted picture, an empty paragraph) does
 * not make a page a changed page, here or in the code that cuts the file.
 */
import type { ChangeColours } from './formatting';
import { isBlank, type PdfChar, type PdfReading, type PdfShape } from './pdf';
import type { CheckFailure } from './report';
import { STATIC_STYLE } from './stories';

/** The colour of moved text. */
const MOVED_COLOUR = '008000';

export interface ChangedPagesResult {
  /** Why not every changed page is in the file; undefined when every one is. */
  kept?: CheckFailure;
  /** Why the file is not a true extract of the full PDF; undefined when it is. */
  faithful?: CheckFailure;
  /** What was confirmed, when both hold. */
  note?: string;
}

/** A PDF states a colour to a few decimal places: allow for the rounding, and for no more. */
function isColour(colour: string, target: string): boolean {
  if (colour.length !== 6) return false;
  for (let i = 0; i < 6; i += 2) if (Math.abs(parseInt(colour.slice(i, i + 2), 16) - parseInt(target.slice(i, i + 2), 16)) > 1) return false;
  return true;
}

const at = (n: number): string => (Number.isFinite(n) ? n.toFixed(2) : '?');
const charKey = (char: PdfChar): string => `${char.c} ${char.color} ${at(char.x)} ${at(char.y)} ${at(char.size)}`;
const shapeKey = (shape: PdfShape): string => `${shape.kind} ${shape.color} ${at(shape.x1)} ${at(shape.y1)} ${at(shape.x2)} ${at(shape.y2)}`;

/** A reading, page by page. */
function byPage(reading: PdfReading): { chars: PdfChar[]; shapes: PdfShape[] }[] {
  const pages = Array.from({ length: reading.pages }, () => ({ chars: [] as PdfChar[], shapes: [] as PdfShape[] }));
  for (const char of reading.chars) pages[char.page - 1]?.chars.push(char);
  for (const shape of reading.shapes) pages[shape.page - 1]?.shapes.push(shape);
  return pages;
}

/**
 * Everything a page draws, as one text: two pages draw the same things exactly when their texts are equal.
 * (The order in which a file draws its page is left out of it: only what is drawn, where and in which colour.)
 */
function everythingOn(page: { chars: PdfChar[]; shapes: PdfShape[] }, size: [number, number] | undefined): string {
  return [`${at(size?.[0] ?? NaN)} x ${at(size?.[1] ?? NaN)}`, ...page.chars.map(charKey).sort(), '--', ...page.shapes.map(shapeKey).sort()].join('\n');
}

/** Page numbers as a reader lists them: "1, 6-9, 14". */
function listed(pages: number[]): string {
  const runs: string[] = [];
  let first = pages[0];
  let last = pages[0];
  const close = (): void => {
    if (first === undefined || last === undefined) return;
    runs.push(first === last ? `${first}` : last === first + 1 ? `${first}, ${last}` : `${first}-${last}`);
  };
  for (const page of pages.slice(1)) {
    if (last !== undefined && page === last + 1) last = page;
    else {
      close();
      first = last = page;
    }
  }
  close();
  return runs.join(', ');
}

/** The two sentences the first page may carry: the pages listed, or (when the list would be too long) counted. */
export const expectedNotes = (pages: number[], total: number): string[] => [
  `Changed pages only: this file holds ${pages.length === 1 ? 'page' : 'pages'} ${listed(pages)} of the ${total} pages of the full redline.`,
  `Changed pages only: this file holds ${pages.length} of the ${total} pages of the full redline.`,
];

const withoutBlanks = (text: string): string => [...text].filter((c) => !isBlank(c)).join('');

/** The pages of the full PDF (after the cover) on which a mark of this redline is drawn. */
export function markedPages(full: PdfReading, colours: ChangeColours): number[] {
  const marks = [colours.inserted, colours.deleted, MOVED_COLOUR, STATIC_STYLE.shadeFill];
  const marked = new Set<number>();
  for (const shape of full.shapes) {
    if (shape.page > 1 && (shape.kind === 'line' || shape.kind === 'fill') && marks.some((mark) => isColour(shape.color, mark))) marked.add(shape.page);
  }
  return [...marked].sort((a, b) => a - b);
}

export function compareChangedPages(full: PdfReading, extract: PdfReading, colours: ChangeColours): ChangedPagesResult {
  const unchecked: CheckFailure = { message: 'This could not be checked, because the file is not a true extract of the PDF (see the other check).' };
  if (full.pages < 1 || extract.pages < 1) return { faithful: { message: 'One of the two PDFs has no pages.' }, kept: unchecked };
  const fullPages = byPage(full);
  const extractPages = byPage(extract);
  const fullText = fullPages.map((page, i) => everythingOn(page, full.sizes[i]));

  // The pages after the first: each must be a page of the full PDF, later than the one before it.
  const holds: number[] = [1];
  let next = 2;
  for (let i = 1; i < extractPages.length; i++) {
    const text = everythingOn(extractPages[i]!, extract.sizes[i]);
    let found = 0;
    for (let n = next; n <= full.pages && !found; n++) if (fullText[n - 1] === text) found = n;
    if (!found) {
      const elsewhere = fullText.findIndex((other) => other === text) + 1;
      return {
        faithful: elsewhere
          ? { message: 'The pages of the changed-pages PDF are not in the order of the PDF (or a page is there twice).', where: `page ${i + 1} of the changed-pages PDF`, expected: `a page after page ${holds[holds.length - 1]} of the PDF`, found: `page ${elsewhere} of the PDF` }
          : { message: 'A page of the changed-pages PDF is not a page of the PDF: it does not draw exactly what any page of the PDF draws.', where: `page ${i + 1} of the changed-pages PDF` },
        kept: unchecked,
      };
    }
    holds.push(found);
    next = found + 1;
  }

  // The first page: the cover page as it is, and the line that says what the file holds.
  const cover = fullPages[0]!;
  const first = extractPages[0]!;
  const coverPage = 'page 1 of the changed-pages PDF';
  const sameSize = at(full.sizes[0]?.[0] ?? NaN) === at(extract.sizes[0]?.[0] ?? NaN) && at(full.sizes[0]?.[1] ?? NaN) === at(extract.sizes[0]?.[1] ?? NaN);
  if (!sameSize || first.shapes.map(shapeKey).sort().join('\n') !== cover.shapes.map(shapeKey).sort().join('\n')) {
    return { faithful: { message: "The first page of the changed-pages PDF is not the PDF's cover page: its lines, shapes or size differ.", where: coverPage }, kept: unchecked };
  }
  const left = new Map<string, number>();
  for (const char of cover.chars) left.set(charKey(char), (left.get(charKey(char)) ?? 0) + 1);
  const added: PdfChar[] = [];
  for (const char of first.chars) {
    const key = charKey(char);
    const count = left.get(key) ?? 0;
    if (count > 0) left.set(key, count - 1);
    else added.push(char);
  }
  if ([...left.values()].some((count) => count > 0)) {
    return { faithful: { message: "The first page of the changed-pages PDF is not the PDF's cover page: some of the cover page's text is missing or moved.", where: coverPage }, kept: unchecked };
  }
  const said = added.map((char) => char.c).join('');
  const notes = expectedNotes(holds, full.pages);
  if (!notes.some((note) => withoutBlanks(note) === said)) {
    return {
      faithful: {
        message: said ? 'What the first page of the changed-pages PDF says it holds is not what it holds (or something else was added to the page).' : 'The first page of the changed-pages PDF does not say which pages the file holds.',
        where: coverPage,
        expected: notes[0],
        found: said ? `(without its spaces) ${said.slice(0, 300)}` : '(nothing added to the cover page)',
      },
      kept: unchecked,
    };
  }
  // The line must be there for a reader: dark, of a readable size, on the page, and not printed over the cover's own text.
  const [width, height] = extract.sizes[0] ?? [0, 0];
  const legible = (char: PdfChar): boolean => char.color.length === 6 && [0, 2, 4].every((i) => parseInt(char.color.slice(i, i + 2), 16) <= 0x80) && char.size >= 7 && char.x >= 0 && char.x + char.width <= width && char.y >= 0 && char.y + char.size <= height;
  if (!added.every(legible)) {
    return { faithful: { message: 'The line on the first page that says which pages the file holds is not plainly legible (too small, too pale, or off the page).', where: coverPage }, kept: unchecked };
  }
  const over = (a: PdfChar, b: PdfChar): boolean => a.x < b.x + b.width && b.x < a.x + a.width && a.y < b.y + 0.8 * b.size && b.y < a.y + 0.8 * a.size;
  if (added.some((char) => cover.chars.some((other) => over(char, other)))) {
    return { faithful: { message: "The line on the first page that says which pages the file holds is printed over the cover page's own text.", where: coverPage }, kept: unchecked };
  }

  // Every page that holds a mark must be among them.
  const marked = markedPages(full, colours);
  const missing = marked.filter((page) => !holds.includes(page));
  if (missing.length > 0) {
    return {
      kept: {
        message: `Page ${missing[0]} of the PDF holds a marked change and is not in the changed-pages PDF${missing.length > 1 ? ` (nor ${missing.length === 2 ? 'is one other such page' : `are ${missing.length - 1} other such pages`})` : ''}.`,
        where: `page ${missing[0]} of the PDF`,
        expected: `pages ${listed([1, ...marked])}`,
        found: `pages ${listed(holds)}`,
      },
    };
  }
  const beyond = holds.length - 1 - marked.length;
  const which = marked.length === 0 ? 'no page after it has a change marked on it' : `${marked.length === 1 ? 'the one page' : `all ${marked.length} pages`} on which a change is marked`;
  return { note: `Holds ${holds.length === 1 ? 'page' : 'pages'} ${listed(holds)} of the PDF's ${full.pages}: the cover page and ${which}${beyond > 0 ? `, and ${beyond} more` : ''}.` };
}
