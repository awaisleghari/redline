/**
 * The Checker's check of the changed-pages PDF: the file that is meant to hold the cover page of the redline's
 * PDF and, after it, every page that holds a marked change.
 *
 * The Checker reads both PDFs for itself (with PDF.js; it shares nothing with the code that cut the file) and
 * asks two things.
 *
 * 1. Is every changed page there? It finds for itself the pages of the full PDF on which a mark is drawn: a line
 *    or a filled shape in the colour of inserted, deleted or moved text (the stroke of an underline or of a
 *    strikethrough), or in the shading of a formatting change. Each of them must be in the changed-pages PDF,
 *    with one exception. A change in a running header or footer is printed again on every page the header or
 *    footer runs on, and so would make every page a changed page. A page whose only marks stand in the top or
 *    bottom margin, and are the same marks over the same text at the same place as on an earlier page, need not
 *    be kept: the change is shown where it first appears. A mark in the main text always keeps its page.
 *
 * 2. Is the file true? Each of its pages must be a page of the full PDF, drawing exactly the same characters,
 *    lines, shapes and pictures in the same places and colours, and the pages must follow in the full PDF's
 *    order. Its first page must be the full PDF's cover page with one thing added: a line, plainly legible and
 *    clear of the cover's text, that says truly which pages of how many the file holds.
 *
 * What this cannot see: a change that draws no mark on its page (an inserted picture, an empty paragraph) does
 * not make a page a changed page, here or in the code that cuts the file.
 */
import { NS } from '../common/namespaces';
import type { ChangeColours } from './formatting';
import { isBlank, type PdfChar, type PdfReading, type PdfShape } from './pdf';
import type { CheckFailure } from './report';
import { STATIC_STYLE } from './stories';
import { attribute, child, descendants, is, type XmlElement } from './xml';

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

/** Said after it when a page left out repeats a header's or footer's change. */
const SHOWN_ONCE = 'A change in a header or footer is shown on the first page it appears on, not on every page.';

/**
 * The sentences the first page may carry: the pages listed, or (when the list would be too long) counted; and,
 * after either, the sentence about headers and footers. That sentence must be there when a page left out
 * repeats such a change (`once`). It is a true statement of the rule either way, so it is never an error.
 */
export function expectedNotes(pages: number[], total: number, once = false): string[] {
  const holds = [
    `Changed pages only: this file holds ${pages.length === 1 ? 'page' : 'pages'} ${listed(pages)} of the ${total} pages of the full redline.`,
    `Changed pages only: this file holds ${pages.length} of the ${total} pages of the full redline.`,
  ];
  const withRule = holds.map((sentence) => `${sentence} ${SHOWN_ONCE}`);
  return once ? withRule : [...holds, ...withRule];
}

const withoutBlanks = (text: string): string => [...text].filter((c) => !isBlank(c)).join('');

/** How far in from the top and the bottom edge of a page the main text begins, in points. Headers and footers stand in those bands. */
export interface Margins {
  top: number;
  bottom: number;
}
/** No bands: every mark is taken as a mark in the main text. */
export const NO_MARGINS: Margins = { top: 0, bottom: 0 };

/**
 * The bands that no section's main text enters: the smallest top margin and the smallest bottom margin that any
 * section of the document states. (A section that states none, or states one this cannot read, leaves no band:
 * every mark then counts as a mark in the main text, which keeps more pages, never fewer.)
 */
export function marginsOf(document: XmlElement): Margins {
  let top = Infinity;
  let bottom = Infinity;
  for (const element of descendants(document)) {
    if (!is(element, NS.w, 'sectPr')) continue;
    const stated = child(element, NS.w, 'pgMar');
    const [t, b] = [attribute(stated ?? element, NS.w, 'top'), attribute(stated ?? element, NS.w, 'bottom')];
    if (!stated || !/^-?\d+$/.test(t ?? '') || !/^-?\d+$/.test(b ?? '')) return NO_MARGINS;
    // (Twentieths of a point. A margin written as negative is one the text keeps to whatever the header's height.)
    top = Math.min(top, Math.abs(Number(t)) / 20);
    bottom = Math.min(bottom, Math.abs(Number(b)) / 20);
  }
  return Number.isFinite(top) && Number.isFinite(bottom) ? { top, bottom } : NO_MARGINS;
}

/** Two things stand at the same place when no edge differs by more than this (points). */
const SAME_PLACE = 0.25;
const close = (a: number, b: number): boolean => Math.abs(a - b) <= SAME_PLACE;
/** Two plain colours that a PDF's rounding cannot tell apart. (A colour that is not plain is the same as nothing.) */
const sameColour = (a: string, b: string): boolean => a.length === 6 && isColour(b, a);

export interface MarkedPages {
  /** The pages (after the cover) that must be in the changed-pages PDF, in order. */
  pages: number[];
  /** The pages whose only marks repeat a header's or footer's change already shown on an earlier page. */
  repeats: number[];
}

/**
 * The pages of the full PDF (after the cover) on which a mark of this redline is drawn, and which of them must be
 * kept: every page with a mark in the main text, and every page on which a mark in the top or bottom margin, or
 * the text it marks, is not what an earlier page already showed at that place.
 */
export function markedPages(full: PdfReading, colours: ChangeColours, margins: Margins = NO_MARGINS): MarkedPages {
  const lineColours = [colours.inserted, colours.deleted, MOVED_COLOUR];
  const shade = STATIC_STYLE.shadeFill;
  const isMark = (shape: PdfShape): boolean => (shape.kind === 'line' || shape.kind === 'fill') && [...lineColours, shade].some((mark) => isColour(shape.color, mark));
  /** Is the type on the line the mark is drawn on (or under, or through)? `slack` widens the answer. */
  const onTheLineOf = (char: PdfChar, mark: PdfShape, slack: number): boolean => char.y >= mark.y1 - char.size - slack && char.y <= mark.y2 + 0.5 * char.size + slack;
  /** Is the character one that the shading of a formatting change lies behind? */
  const shadedBy = (char: PdfChar, mark: PdfShape): boolean =>
    isColour(mark.color, shade) && char.x + char.width / 2 >= mark.x1 - 1 && char.x + char.width / 2 <= mark.x2 + 1 && char.y >= mark.y1 - 0.5 * char.size && char.y <= mark.y2 + 0.2 * char.size;

  const result: MarkedPages = { pages: [], repeats: [] };
  /** The marks that earlier pages drew in their margins, and the characters printed on those marks' lines. */
  const shown: PdfShape[] = [];
  const printed = new Map<string, PdfChar[]>();
  const wasShown = (mark: PdfShape): boolean => shown.some((one) => one.kind === mark.kind && sameColour(one.color, mark.color) && close(one.x1, mark.x1) && close(one.y1, mark.y1) && close(one.x2, mark.x2) && close(one.y2, mark.y2));
  const wasPrinted = (char: PdfChar): boolean => (printed.get(char.c) ?? []).some((one) => sameColour(one.color, char.color) && close(one.x, char.x) && close(one.y, char.y) && close(one.size, char.size));

  byPage(full).forEach((page, index) => {
    const marks = index === 0 ? [] : page.shapes.filter(isMark);
    if (marks.length === 0) return;
    const [, height] = full.sizes[index] ?? [0, 0];
    const [, floor] = full.origins[index] ?? [0, 0];
    const banded = margins.top > 0 && margins.bottom > 0 && margins.top + margins.bottom < height;
    const inMargin = (mark: PdfShape): boolean => banded && [mark.x1, mark.y1, mark.x2, mark.y2].every(Number.isFinite) && (mark.y1 - floor > height - margins.top || mark.y2 - floor < margins.bottom);
    const running = marks.filter(inMargin);
    let needed = running.length < marks.length;
    if (!needed) {
      // Every mark here is a header's or a footer's. The page is needed unless each was shown before, over the same text.
      const marked = page.chars.filter((char) => running.some((mark) => (!lineColours.every((colour) => !isColour(char.color, colour)) || char.color.length !== 6) && onTheLineOf(char, mark, 0)) || running.some((mark) => shadedBy(char, mark)));
      needed = !running.every(wasShown) || !marked.every(wasPrinted);
      if (!needed) result.repeats.push(index + 1);
    }
    if (needed) result.pages.push(index + 1);
    for (const mark of running) if (!wasShown(mark)) shown.push(mark);
    for (const char of page.chars) {
      if (!running.some((mark) => onTheLineOf(char, mark, 6)) || wasPrinted(char)) continue;
      let list = printed.get(char.c);
      if (!list) printed.set(char.c, (list = []));
      list.push(char);
    }
  });
  return result;
}

export function compareChangedPages(full: PdfReading, extract: PdfReading, colours: ChangeColours, margins: Margins = NO_MARGINS): ChangedPagesResult {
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
  const marked = markedPages(full, colours, margins);
  const notes = expectedNotes(holds, full.pages, marked.repeats.some((page) => !holds.includes(page)));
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
  // Nor over anything else the cover draws (a pale background apart), which would hide it as well as text would.
  const pale = (colour: string): boolean => colour.length === 6 && [0, 2, 4].every((i) => parseInt(colour.slice(i, i + 2), 16) >= 0xe0);
  const drawn = cover.shapes.filter((shape) => [shape.x1, shape.y1, shape.x2, shape.y2].every(Number.isFinite) && !(shape.kind === 'fill' && pale(shape.color)));
  if (added.some((char) => drawn.some((shape) => char.x < shape.x2 && shape.x1 < char.x + char.width && char.y - 0.25 * char.size < shape.y2 && shape.y1 < char.y + 0.8 * char.size))) {
    return { faithful: { message: 'The line on the first page that says which pages the file holds is printed over a line, a shape or a picture of the cover page.', where: coverPage }, kept: unchecked };
  }

  // Every page that must be kept must be among them.
  const missing = marked.pages.filter((page) => !holds.includes(page));
  if (missing.length > 0) {
    return {
      kept: {
        message: `Page ${missing[0]} of the PDF holds a marked change and is not in the changed-pages PDF${missing.length > 1 ? ` (nor ${missing.length === 2 ? 'is one other such page' : `are ${missing.length - 1} other such pages`})` : ''}.`,
        where: `page ${missing[0]} of the PDF`,
        expected: `pages ${listed([1, ...marked.pages])}`,
        found: `pages ${listed(holds)}`,
      },
    };
  }
  const count = marked.pages.length;
  const beyond = holds.length - 1 - count;
  const which = count === 0 ? 'no page after it has a change marked on it' : `${count === 1 ? 'the one page' : `all ${count} pages`} on which a change is marked`;
  const repeats = marked.repeats.length;
  const once = repeats === 0 ? '' : ` A change in a header or footer counts on the first page it appears on: ${repeats === 1 ? 'one more page repeats' : `${repeats} more pages repeat`} such a change and need not be kept.`;
  return { note: `Holds ${holds.length === 1 ? 'page' : 'pages'} ${listed(holds)} of the PDF's ${full.pages}: the cover page and ${which}${beyond > 0 ? `, and ${beyond} more` : ''}.${once}` };
}
