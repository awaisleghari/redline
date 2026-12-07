/**
 * The changed-pages PDF: the cover page of the redline's PDF, and after it only the pages that hold a marked
 * change. For a long contract with a few changes, the few pages worth reading.
 *
 * It is cut from the PDF the page already has, here in the browser: nothing more is sent anywhere. A page is
 * kept when the PDF draws one of the redline's marks on it: a line in the colour of inserted, deleted or moved
 * text (the stroke of an underline or a strikethrough), or the shading of a formatting change. Text that is
 * merely in one of those colours does not count (a form may print its own notes in red), and nor does a picture.
 * Where this reading is unsure of a colour, the page is kept: a page too many does no harm, a changed page left out would.
 *
 * The pages are copied as they are. One line is added to the cover page, saying which pages of how many the file
 * holds. The Checker, reading both PDFs for itself, confirms that no page left out holds a mark and that every
 * page kept is a page of the full PDF (src/checker/changed-pages.ts); the file is not offered otherwise.
 *
 * This reads the PDF's drawing instructions itself, with pdf-lib to open and cut the file. (The Checker reads
 * PDFs with PDF.js, and shares nothing with this.)
 */
import { decodePDFRawStream, PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, PDFRawStream, PDFRef, rgb, StandardFonts, type PDFPage } from 'pdf-lib';
import { DELETED_COLOR, FORMAT_CHANGE_FILL, INSERTED_COLOR } from './static-redline';

/** The colour of moved text (CHANGE_STYLE in static-redline.ts). */
const MOVED_COLOR = '008000';
/** Every colour a line of the redline's marks can be drawn in. Which of them this redline uses is read from its cover page. */
const LINE_COLORS = [INSERTED_COLOR.standard, INSERTED_COLOR.alternative, DELETED_COLOR.standard, DELETED_COLOR.alternative, MOVED_COLOR];

export class ChangedPagesError extends Error {}

export interface ChangedPages {
  /** The changed-pages PDF. */
  pdf: Uint8Array;
  /** The pages of the full PDF it holds, from 1, in order. The first is always the cover page. */
  kept: number[];
  /** How many pages the full PDF has. */
  total: number;
}

/** "1, 6-9, 14": page numbers as a reader would list them. */
export function pageList(pages: number[]): string {
  const parts: string[] = [];
  for (let i = 0; i < pages.length; i++) {
    let end = i;
    while (end + 1 < pages.length && pages[end + 1] === pages[end]! + 1) end++;
    parts.push(end === i ? String(pages[i]) : end === i + 1 ? `${pages[i]}, ${pages[end]}` : `${pages[i]}-${pages[end]}`);
    i = end;
  }
  return parts.join(', ');
}

/** The line added to the cover page. The Checker composes the same two sentences for itself and looks for one of them. */
export const coverNote = (kept: number[], total: number): string => `Changed pages only: this file holds ${kept.length === 1 ? 'page' : 'pages'} ${pageList(kept)} of the ${total} pages of the full redline.`;
/** Said instead when the list of pages would not fit in a few lines. */
export const coverNoteShort = (kept: number[], total: number): string => `Changed pages only: this file holds ${kept.length} of the ${total} pages of the full redline.`;

// ---------- reading a page's drawing instructions ----------

type Matrix = [number, number, number, number, number, number];
const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];
/** The matrix that applies `first` and then `second`. */
const combine = (first: Matrix, second: Matrix): Matrix => [
  first[0] * second[0] + first[1] * second[2],
  first[0] * second[1] + first[1] * second[3],
  first[2] * second[0] + first[3] * second[2],
  first[2] * second[1] + first[3] * second[3],
  first[4] * second[0] + first[5] * second[2] + second[4],
  first[4] * second[1] + first[5] * second[3] + second[5],
];

/** What one page draws that matters here. */
interface PageFacts {
  /** Colours (upper-case RRGGBB) that lines and filled shapes are drawn in; '?' for a colour that could not be worked out. */
  painted: Set<string>;
  /** Where text stands: each line's left edge, its foot and its head, in points from the page's bottom-left corner. */
  lines: { x: number; bottom: number; top: number }[];
}

type Operand = number | { name: string } | undefined;

const isSpace = (byte: number): boolean => byte === 0 || byte === 9 || byte === 10 || byte === 12 || byte === 13 || byte === 32;
const isDelimiter = (byte: number): boolean => '()<>[]{}/%'.includes(String.fromCharCode(byte));

/**
 * Split drawing instructions into their operators, each with the operands written before it. Only numbers and
 * names are kept as operands; strings, arrays and dictionaries are passed over (as `undefined`).
 */
function* instructions(bytes: Uint8Array): Generator<{ operator: string; operands: Operand[] }> {
  let at = 0;
  let operands: Operand[] = [];
  let depth = 0; // inside [ ] or << >>
  const end = bytes.length;
  while (at < end) {
    const byte = bytes[at]!;
    if (isSpace(byte)) {
      at++;
    } else if (byte === 0x25) {
      // % a comment, to the end of the line
      while (at < end && bytes[at] !== 10 && bytes[at] !== 13) at++;
    } else if (byte === 0x28) {
      // ( a string ), with nested brackets and escapes
      let nested = 1;
      at++;
      while (at < end && nested > 0) {
        if (bytes[at] === 0x5c) at++;
        else if (bytes[at] === 0x28) nested++;
        else if (bytes[at] === 0x29) nested--;
        at++;
      }
      if (depth === 0) operands.push(undefined);
    } else if (byte === 0x3c && bytes[at + 1] === 0x3c) {
      depth++;
      at += 2;
    } else if (byte === 0x3e && bytes[at + 1] === 0x3e) {
      depth = Math.max(0, depth - 1);
      at += 2;
      if (depth === 0) operands.push(undefined);
    } else if (byte === 0x3c) {
      // <a hex string>
      while (at < end && bytes[at] !== 0x3e) at++;
      at++;
      if (depth === 0) operands.push(undefined);
    } else if (byte === 0x5b) {
      depth++;
      at++;
    } else if (byte === 0x5d) {
      depth = Math.max(0, depth - 1);
      at++;
      if (depth === 0) operands.push(undefined);
    } else if (byte === 0x2f) {
      let stop = at + 1;
      while (stop < end && !isSpace(bytes[stop]!) && !isDelimiter(bytes[stop]!)) stop++;
      if (depth === 0) operands.push({ name: String.fromCharCode(...bytes.subarray(at + 1, stop)) });
      at = stop;
    } else if (byte === 0x29 || byte === 0x3e || byte === 0x7b || byte === 0x7d) {
      at++; // a stray delimiter: step over it
    } else {
      let stop = at;
      while (stop < end && !isSpace(bytes[stop]!) && !isDelimiter(bytes[stop]!)) stop++;
      const word = String.fromCharCode(...bytes.subarray(at, stop));
      at = stop;
      if (depth > 0) continue;
      if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(word)) operands.push(Number(word));
      else if (word === 'true' || word === 'false' || word === 'null') operands.push(undefined);
      else {
        if (word === 'ID') {
          // A picture written into the instructions: its data runs to "EI" standing alone.
          while (at < end && !(bytes[at] === 0x45 && bytes[at + 1] === 0x49 && isSpace(bytes[at - 1] ?? 32) && (at + 2 >= end || isSpace(bytes[at + 2]!)))) at++;
          at += 2;
          operands = [];
          continue;
        }
        yield { operator: word, operands };
        operands = [];
      }
    }
  }
}

const channel = (value: number): string => Math.max(0, Math.min(255, Math.round(value * 255))).toString(16).padStart(2, '0').toUpperCase();
/**
 * How a colour is stated: 'plain' (grey, or red, green and blue), a 'pattern' (a picture or a blend used as the
 * paint: never the colour of a mark), or some 'other' way that this reading does not work out.
 */
type Space = 'plain' | 'pattern' | 'other';
/** Not the colour of any mark. */
const PATTERN = 'pattern';
/** A colour this reading could not work out: taken as possibly a mark's. */
const UNSURE = '?';
/** The colour set by a colour operator, as RRGGBB. */
function colourOf(operands: Operand[], space: Space): string {
  if (space === 'pattern') return PATTERN;
  if (space === 'other' || operands.length === 0 || !operands.every((one): one is number => typeof one === 'number')) return UNSURE;
  const n = operands as number[];
  if (n.length === 1) return channel(n[0]!).repeat(3);
  if (n.length === 3) return channel(n[0]!) + channel(n[1]!) + channel(n[2]!);
  return UNSURE;
}
/** The way of stating colours that a name stands for, on a page with these resources. */
function spaceOf(name: string, resources: PDFDict | undefined): Space {
  if (name === 'DeviceRGB' || name === 'DeviceGray') return 'plain';
  if (name === 'Pattern') return 'pattern';
  const own = resources?.lookupMaybe(PDFName.of('ColorSpace'), PDFDict)?.lookup(PDFName.of(name));
  const family = own instanceof PDFArray ? own.lookup(0) : own;
  return family === PDFName.of('Pattern') ? 'pattern' : 'other';
}

const STROKES = new Set(['S', 's', 'B', 'B*', 'b', 'b*']);
const FILLS = new Set(['f', 'F', 'f*', 'B', 'B*', 'b', 'b*']);
const SHOWS_TEXT = new Set(['Tj', 'TJ', "'", '"']);

/** The decoded bytes of a page's (or a form's) drawing instructions. */
function streamBytes(object: unknown, document: PDFDocument): Uint8Array[] {
  const resolved = object instanceof PDFRef ? document.context.lookup(object) : object;
  if (resolved instanceof PDFArray) return resolved.asArray().flatMap((one) => streamBytes(one, document));
  if (resolved instanceof PDFRawStream) return [decodePDFRawStream(resolved).decode()];
  if (resolved === undefined) return [];
  throw new ChangedPagesError('a page of the PDF could not be read');
}

function readPage(page: PDFPage, document: PDFDocument): PageFacts {
  const facts: PageFacts = { painted: new Set(), lines: [] };
  const seen = new Set<unknown>();

  const run = (chunks: Uint8Array[], resources: PDFDict | undefined, start: Matrix, depthLeft: number): void => {
    let state = { fill: '000000', stroke: '000000', fillSpace: 'plain' as Space, strokeSpace: 'plain' as Space, ctm: start, size: 0, leading: 0 };
    const stack: (typeof state)[] = [];
    let text: Matrix = IDENTITY;
    let line: Matrix = IDENTITY;
    const nextLine = (dx: number, dy: number): void => {
      line = combine([1, 0, 0, 1, dx, dy], line);
      text = line;
    };
    const numbers = (operands: Operand[], count: number): number[] | undefined => {
      const tail = operands.slice(-count);
      return tail.length === count && tail.every((one): one is number => typeof one === 'number') ? (tail as number[]) : undefined;
    };
    // The instructions of a page may be split over several streams: they read as one.
    const whole = chunks.length === 1 ? chunks[0]! : chunks.reduce((joined, chunk) => {
      const next = new Uint8Array(joined.length + chunk.length + 1);
      next.set(joined);
      next[joined.length] = 10;
      next.set(chunk, joined.length + 1);
      return next;
    }, new Uint8Array());
    for (const { operator, operands } of instructions(whole)) {
      if (operator === 'q') stack.push({ ...state });
      else if (operator === 'Q') state = stack.pop() ?? state;
      else if (operator === 'cm') {
        const m = numbers(operands, 6);
        if (m) state.ctm = combine(m as Matrix, state.ctm);
      } else if (operator === 'rg' || operator === 'g' || operator === 'k') {
        // (Colours stated as four inks, "k", are not worked out.)
        state.fillSpace = operator === 'k' ? 'other' : 'plain';
        state.fill = colourOf(operands, state.fillSpace);
      } else if (operator === 'RG' || operator === 'G' || operator === 'K') {
        state.strokeSpace = operator === 'K' ? 'other' : 'plain';
        state.stroke = colourOf(operands, state.strokeSpace);
      } else if (operator === 'cs' || operator === 'CS') {
        const space = spaceOf((operands[operands.length - 1] as { name?: string } | undefined)?.name ?? '', resources);
        const first = space === 'plain' ? '000000' : space === 'pattern' ? PATTERN : UNSURE;
        if (operator === 'cs') [state.fillSpace, state.fill] = [space, first];
        else [state.strokeSpace, state.stroke] = [space, first];
      } else if (operator === 'sc' || operator === 'scn') state.fill = colourOf(operands, state.fillSpace);
      else if (operator === 'SC' || operator === 'SCN') state.stroke = colourOf(operands, state.strokeSpace);
      else if (STROKES.has(operator) || FILLS.has(operator)) {
        if (STROKES.has(operator)) facts.painted.add(state.stroke);
        if (FILLS.has(operator)) facts.painted.add(state.fill);
      } else if (operator === 'BT') text = line = IDENTITY;
      else if (operator === 'Tf') state.size = numbers(operands, 1)?.[0] ?? state.size;
      else if (operator === 'TL') state.leading = numbers(operands, 1)?.[0] ?? state.leading;
      else if (operator === 'Tm') {
        const m = numbers(operands, 6);
        if (m) text = line = m as Matrix;
      } else if (operator === 'Td' || operator === 'TD') {
        const m = numbers(operands, 2);
        if (m) {
          if (operator === 'TD') state.leading = -m[1]!;
          nextLine(m[0]!, m[1]!);
        }
      } else if (operator === 'T*') nextLine(0, -state.leading);
      else if (SHOWS_TEXT.has(operator)) {
        if (operator !== 'Tj' && operator !== 'TJ') nextLine(0, -state.leading);
        const toPage = combine(text, state.ctm);
        const height = Math.abs(state.size) * Math.hypot(toPage[2], toPage[3]);
        facts.lines.push({ x: toPage[4], bottom: toPage[5] - 0.3 * height, top: toPage[5] + height });
      } else if (operator === 'Do') {
        // Drawing that is kept apart and used by name: read it too, in place.
        const name = (operands[operands.length - 1] as { name?: string } | undefined)?.name;
        const xObjects = resources?.lookupMaybe(PDFName.of('XObject'), PDFDict);
        const target = name && xObjects ? xObjects.lookup(PDFName.of(name)) : undefined;
        if (!(target instanceof PDFRawStream) || target.dict.lookup(PDFName.of('Subtype')) !== PDFName.of('Form')) continue;
        if (depthLeft === 0 || seen.has(target)) {
          facts.painted.add(UNSURE);
          continue;
        }
        seen.add(target);
        const matrix = target.dict.lookupMaybe(PDFName.of('Matrix'), PDFArray)?.asArray().map((one) => (one instanceof PDFNumber ? one.asNumber() : NaN));
        const placed = matrix && matrix.length === 6 && matrix.every((one) => Number.isFinite(one)) ? combine(matrix as Matrix, state.ctm) : state.ctm;
        run([decodePDFRawStream(target).decode()], target.dict.lookupMaybe(PDFName.of('Resources'), PDFDict) ?? resources, placed, depthLeft - 1);
        seen.delete(target);
      }
    }
  };

  run(streamBytes(page.node.get(PDFName.of('Contents')), document), page.node.Resources(), IDENTITY, 8);
  return facts;
}

// ---------- which pages, and the file ----------

/** A PDF states a colour to a few decimal places; allow for the rounding. */
function near(colour: string, target: string): boolean {
  if (colour.length !== 6) return false;
  for (let i = 0; i < 6; i += 2) if (Math.abs(parseInt(colour.slice(i, i + 2), 16) - parseInt(target.slice(i, i + 2), 16)) > 3) return false;
  return true;
}

/** Links that lead to another page of the file hold on to that page: only links to the web are kept. */
function keepOnlyWebLinks(page: PDFPage): void {
  const annotations = page.node.Annots();
  if (!annotations) return;
  const kept = annotations.asArray().filter((entry) => {
    const annotation = page.doc.context.lookupMaybe(entry, PDFDict);
    const action = annotation?.lookupMaybe(PDFName.of('A'), PDFDict);
    return annotation?.lookup(PDFName.of('Subtype')) === PDFName.of('Link') && !annotation.has(PDFName.of('Dest')) && action?.lookup(PDFName.of('S')) === PDFName.of('URI');
  });
  if (kept.length > 0) page.node.set(PDFName.of('Annots'), page.doc.context.obj(kept));
  else page.node.delete(PDFName.of('Annots'));
}

/** Break a sentence into lines no wider than `width`. */
function wrap(sentence: string, widthOf: (text: string) => number, width: number): string[] {
  const lines: string[] = [];
  let line = '';
  for (const word of sentence.split(' ')) {
    const longer = line ? `${line} ${word}` : word;
    if (line && widthOf(longer) > width) {
      lines.push(line);
      line = word;
    } else line = longer;
  }
  if (line) lines.push(line);
  return lines;
}

const NOTE_SIZE = 9;
const NOTE_LEADING = 12;
const NOTE_MAX_LINES = 5;

/**
 * Cut the changed-pages PDF from the full one. When no page after the cover holds a mark, the file holds the
 * cover page alone and says so: the Checker can then confirm that there was nothing to keep, and the page tells
 * the user so instead of offering the file.
 */
export async function makeChangedPagesPdf(pdf: Uint8Array): Promise<ChangedPages> {
  let source: PDFDocument;
  try {
    source = await PDFDocument.load(pdf, { updateMetadata: false });
  } catch {
    throw new ChangedPagesError('the PDF could not be opened');
  }
  const pages = source.getPages();
  const total = pages.length;
  if (total === 0) throw new ChangedPagesError('the PDF has no pages');
  const facts = pages.map((page) => {
    try {
      return readPage(page, source);
    } catch {
      // A page that cannot be read is kept.
      return { painted: new Set([UNSURE]), lines: [] } satisfies PageFacts;
    }
  });

  // The cover page shows the redline's own marks in its legend: those are the colours this redline uses.
  // (If the legend's three are not all found there, every colour a mark can have is looked for.)
  const onCover = LINE_COLORS.filter((colour) => [...facts[0]!.painted].some((painted) => near(painted, colour)));
  const shows = (...colours: string[]): boolean => colours.some((colour) => onCover.includes(colour));
  const lineColours = shows(INSERTED_COLOR.standard, INSERTED_COLOR.alternative) && shows(DELETED_COLOR.standard, DELETED_COLOR.alternative) && shows(MOVED_COLOR) ? onCover : LINE_COLORS;
  const marked = (page: PageFacts): boolean => [...page.painted].some((painted) => painted === UNSURE || near(painted, FORMAT_CHANGE_FILL) || lineColours.some((colour) => near(painted, colour)));
  const kept = [1, ...facts.map((page, index) => (index > 0 && marked(page) ? index + 1 : 0)).filter((n) => n > 0)];

  for (const n of kept) keepOnlyWebLinks(pages[n - 1]!);
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(source, kept.map((n) => n - 1))) out.addPage(page);
  out.setTitle('Redline: changed pages only');

  // The line on the cover page, in the widest clear band of the page (under the cover's own text, as a rule).
  const cover = out.getPage(0);
  const font = await out.embedFont(StandardFonts.Helvetica);
  const { width, height } = cover.getSize();
  const left = Math.max(36, Math.min(144, Math.min(...facts[0]!.lines.map((one) => one.x).filter((x) => x >= 0 && x < width / 2), 72)));
  const widthOf = (text: string): number => font.widthOfTextAtSize(text, NOTE_SIZE);
  let lines = wrap(coverNote(kept, total), widthOf, width - 2 * left);
  if (lines.length > NOTE_MAX_LINES) lines = wrap(coverNoteShort(kept, total), widthOf, width - 2 * left);
  const need = lines.length * NOTE_LEADING + 16;
  // Clear bands: between the lines of text, from the head of the page to its foot.
  const taken = facts[0]!.lines.filter((one) => one.top > 0 && one.bottom < height).sort((a, b) => b.top - a.top);
  const bands: { top: number; bottom: number }[] = [];
  let ceiling = height - 18;
  for (const one of taken) {
    if (ceiling - one.top > 0) bands.push({ top: ceiling, bottom: one.top });
    ceiling = Math.min(ceiling, one.bottom);
  }
  bands.push({ top: ceiling, bottom: 18 });
  const room = bands.filter((band) => band.top - band.bottom >= need).sort((a, b) => b.top - b.bottom - (a.top - a.bottom))[0];
  // Under the text that ends above the band; in the page's top margin when the band is the margin itself. If no band is deep enough, the foot of the page.
  const head = room ? (room.top >= height - 18 - 0.5 ? room.bottom + need - 4 : room.top - 14) : 18 + lines.length * NOTE_LEADING;
  lines.forEach((text, index) => cover.drawText(text, { x: left, y: head - NOTE_SIZE - index * NOTE_LEADING, size: NOTE_SIZE, font, color: rgb(0.25, 0.25, 0.25) }));

  const bytes = await out.save();
  // The file holds the kept pages and no others, in the page list or out of it.
  const held = out.context.enumerateIndirectObjects().filter(([, object]) => object instanceof PDFDict && object.lookup(PDFName.of('Type')) === PDFName.of('Page')).length;
  if (held !== kept.length || out.getPageCount() !== kept.length) throw new ChangedPagesError('the changed-pages PDF would hold pages it should not');
  return { pdf: bytes, kept, total };
}
