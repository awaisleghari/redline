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
 * One exception. A change in a running header or footer is printed again on every page the header or footer runs
 * on, and would make every page a changed page. So a page whose only marks stand in the top or bottom margin is
 * kept the first time those marks appear, and left out where it only repeats, at the same place and over the same
 * text, what an earlier page showed. The cover page then says so. A mark in the main text always keeps its page.
 * (Where the margins are is read from the redline's Word file; without it, every mark counts as the main text's.)
 *
 * The pages are copied as they are. One line is added to the cover page, saying which pages of how many the file
 * holds. The Checker, reading both PDFs for itself, confirms that no page left out holds a mark and that every
 * page kept is a page of the full PDF (src/checker/changed-pages.ts); the file is not offered otherwise.
 *
 * This reads the PDF's drawing instructions itself, with pdf-lib to open and cut the file. (The Checker reads
 * PDFs with PDF.js, and shares nothing with this.)
 */
import { decodePDFRawStream, PDFArray, PDFDict, PDFDocument, PDFName, PDFNumber, PDFRawStream, PDFRef, rgb, StandardFonts, type PDFPage } from 'pdf-lib';
import { unzip } from '../common/zip';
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

/** Added to the line when a page was left out that only repeats a header's or footer's change. */
const SHOWN_ONCE = ' A change in a header or footer is shown on the first page it appears on, not on every page.';
/** The line added to the cover page. The Checker composes the same sentences for itself and looks for them. */
export const coverNote = (kept: number[], total: number, once = false): string => `Changed pages only: this file holds ${kept.length === 1 ? 'page' : 'pages'} ${pageList(kept)} of the ${total} pages of the full redline.${once ? SHOWN_ONCE : ''}`;
/** Said instead when the list of pages would not fit in a few lines. */
export const coverNoteShort = (kept: number[], total: number, once = false): string => `Changed pages only: this file holds ${kept.length} of the ${total} pages of the full redline.${once ? SHOWN_ONCE : ''}`;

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

interface Box {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
}

/** A line or a filled shape that a page paints. */
interface Paint {
  /** RRGGBB, or '?' for a colour that could not be worked out. */
  colour: string;
  /** Where it is, when it is made of straight lines set square to the page; otherwise not known. */
  box?: Box;
  /** Everything that decides what is painted and where: equal for two paints only when they are the same shape, colour and place. */
  key: string;
}

/** A piece of text that a page shows. */
interface Shown {
  /** Its fill colour: RRGGBB, or something else when it is not a plain colour. */
  colour: string;
  /** The height of its baseline on the page, when it runs level; otherwise not known. */
  y?: number;
  /** The size of its type, in points. */
  size: number;
  /** Everything that decides which characters are shown and where: equal for two pieces only when they show the same characters in the same places. Absent when that cannot be said. */
  key?: string;
}

/** What one page draws that matters here. */
interface PageFacts {
  /** Colours (upper-case RRGGBB) that lines and filled shapes are drawn in; '?' for a colour that could not be worked out. */
  painted: Set<string>;
  /** Where text stands: each line's left edge, its foot and its head, in points from the page's bottom-left corner. */
  lines: { x: number; bottom: number; top: number }[];
  /** The lines and filled shapes in the colours asked about. */
  paints: Paint[];
  /** The text near the page's top and bottom margins (and any text that does not run level). */
  shown: Shown[];
}

/** The heights on a page where its top margin begins and its bottom margin ends. */
interface Bands {
  top: number;
  bottom: number;
}

/** What to note about a page as it is read. */
interface Wanted {
  /** Is this colour one to record the paints of? */
  colour?: (colour: string) => boolean;
  /** Record the text that stands above `top` or below `bottom` (heights in the page's own coordinates). */
  bands?: Bands;
}

type Operand = number | { name: string } | undefined;

const isSpace = (byte: number): boolean => byte === 0 || byte === 9 || byte === 10 || byte === 12 || byte === 13 || byte === 32;
const isDelimiter = (byte: number): boolean => '()<>[]{}/%'.includes(String.fromCharCode(byte));

/**
 * Split drawing instructions into their operators, each with the operands written before it. Only numbers and
 * names are kept as operands; strings, arrays and dictionaries are passed over (as `undefined`).
 */
function* instructions(bytes: Uint8Array): Generator<{ operator: string; operands: Operand[]; from: number; to: number }> {
  let at = 0;
  /** Where the operands of the next operator begin. */
  let from = 0;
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
      const start = at;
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
          from = at;
          continue;
        }
        yield { operator: word, operands, from, to: start };
        operands = [];
        from = at;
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
const CURVES = new Set(['c', 'v', 'y']);
/** Past this length, a run of text is no longer followed piece by piece (and is then never taken as seen before). */
const CHAIN_LIMIT = 4000;
/** A run of text that is no longer followed. */
const CHAIN_LOST = '\u0000lost';

/** The decoded bytes of a page's (or a form's) drawing instructions. */
function streamBytes(object: unknown, document: PDFDocument): Uint8Array[] {
  const resolved = object instanceof PDFRef ? document.context.lookup(object) : object;
  if (resolved instanceof PDFArray) return resolved.asArray().flatMap((one) => streamBytes(one, document));
  if (resolved instanceof PDFRawStream) return [decodePDFRawStream(resolved).decode()];
  if (resolved === undefined) return [];
  throw new ChangedPagesError('a page of the PDF could not be read');
}

/** A transform as a key: its scaling to six places, its shift to three. */
const matrixKey = (m: Matrix): string => `${m[0].toFixed(6)} ${m[1].toFixed(6)} ${m[2].toFixed(6)} ${m[3].toFixed(6)} ${m[4].toFixed(3)} ${m[5].toFixed(3)}`;
const latin = new TextDecoder('latin1');

/** The state a page's drawing is in: a form drawn on the page starts in the state the page was in. */
interface State {
  fill: string;
  stroke: string;
  fillSpace: Space;
  strokeSpace: Space;
  /** The instruction that set each colour, as written. */
  fillKey: string;
  strokeKey: string;
  ctm: Matrix;
  /** Which font: the number of its object in the file; '' when that cannot be said. */
  font: string;
  size: number;
  leading: number;
  charSpace: number;
  wordSpace: number;
  stretch: number;
  rise: number;
}

function readPage(page: PDFPage, document: PDFDocument, wanted: Wanted = {}): PageFacts {
  const facts: PageFacts = { painted: new Set(), lines: [], paints: [], shown: [] };
  const seen = new Set<unknown>();
  const record = (colour: string, box: Box | undefined, key: string): void => {
    facts.painted.add(colour);
    if (wanted.colour?.(colour)) facts.paints.push({ colour, box, key });
  };

  const run = (chunks: Uint8Array[], resources: PDFDict | undefined, from: State, depthLeft: number): void => {
    let state = { ...from };
    const stack: State[] = [];
    let text: Matrix = IDENTITY;
    let line: Matrix = IDENTITY;
    /** The text shown since the place of the text was last set outright: what decides where the next piece begins. */
    let chain = '';
    /** The path being drawn: the box round it, how it was written, and whether it is all straight lines. */
    let path: Box | undefined;
    let pathKey = '';
    let straight = true;
    const point = (x: number, y: number): void => {
      const [px, py] = [state.ctm[0] * x + state.ctm[2] * y + state.ctm[4], state.ctm[1] * x + state.ctm[3] * y + state.ctm[5]];
      path = path ? { x1: Math.min(path.x1, px), y1: Math.min(path.y1, py), x2: Math.max(path.x2, px), y2: Math.max(path.y2, py) } : { x1: px, y1: py, x2: px, y2: py };
    };
    const endPath = (): void => {
      path = undefined;
      pathKey = '';
      straight = true;
    };
    const nextLine = (dx: number, dy: number): void => {
      line = combine([1, 0, 0, 1, dx, dy], line);
      text = line;
      chain = '';
    };
    const numbers = (operands: Operand[], count: number): number[] | undefined => {
      const tail = operands.slice(-count);
      return tail.length === count && tail.every((one): one is number => typeof one === 'number') ? (tail as number[]) : undefined;
    };
    const written = (operator: string, operands: Operand[]): string => `${operator} ${operands.map((one) => (typeof one === 'number' ? one : typeof one === 'object' ? `/${one.name}` : '?')).join(' ')}`;
    // The instructions of a page may be split over several streams: they read as one.
    const whole = chunks.length === 1 ? chunks[0]! : chunks.reduce((joined, chunk) => {
      const next = new Uint8Array(joined.length + chunk.length + 1);
      next.set(joined);
      next[joined.length] = 10;
      next.set(chunk, joined.length + 1);
      return next;
    }, new Uint8Array());
    for (const { operator, operands, from: start, to } of instructions(whole)) {
      if (operator === 'q') stack.push({ ...state });
      else if (operator === 'Q') state = stack.pop() ?? state;
      else if (operator === 'cm') {
        const m = numbers(operands, 6);
        if (m) state.ctm = combine(m as Matrix, state.ctm);
      } else if (operator === 'rg' || operator === 'g' || operator === 'k') {
        // (Colours stated as four inks, "k", are not worked out.)
        state.fillSpace = operator === 'k' ? 'other' : 'plain';
        state.fill = colourOf(operands, state.fillSpace);
        state.fillKey = written(operator, operands);
      } else if (operator === 'RG' || operator === 'G' || operator === 'K') {
        state.strokeSpace = operator === 'K' ? 'other' : 'plain';
        state.stroke = colourOf(operands, state.strokeSpace);
        state.strokeKey = written(operator, operands);
      } else if (operator === 'cs' || operator === 'CS') {
        const space = spaceOf((operands[operands.length - 1] as { name?: string } | undefined)?.name ?? '', resources);
        const first = space === 'plain' ? '000000' : space === 'pattern' ? PATTERN : UNSURE;
        if (operator === 'cs') [state.fillSpace, state.fill, state.fillKey] = [space, first, written(operator, operands)];
        else [state.strokeSpace, state.stroke, state.strokeKey] = [space, first, written(operator, operands)];
      } else if (operator === 'sc' || operator === 'scn') {
        state.fill = colourOf(operands, state.fillSpace);
        state.fillKey = written(operator, operands);
      } else if (operator === 'SC' || operator === 'SCN') {
        state.stroke = colourOf(operands, state.strokeSpace);
        state.strokeKey = written(operator, operands);
      } else if (operator === 'm' || operator === 'l' || operator === 're') {
        const n = numbers(operands, operator === 're' ? 4 : 2);
        if (!n) straight = false;
        else if (operator === 're') {
          point(n[0]!, n[1]!);
          point(n[0]! + n[2]!, n[1]! + n[3]!);
        } else point(n[0]!, n[1]!);
        pathKey += `${written(operator, operands)};`;
      } else if (CURVES.has(operator)) straight = false;
      else if (operator === 'h') pathKey += 'h;';
      else if (operator === 'n') endPath();
      else if (STROKES.has(operator) || FILLS.has(operator)) {
        // Where the shape is can be said when it is straight lines, set square to the page. (The Checker's reading gives the same box for those.)
        const square = Math.abs(state.ctm[1]) < 1e-9 && Math.abs(state.ctm[2]) < 1e-9;
        const box = straight && square && path && [path.x1, path.y1, path.x2, path.y2].every(Number.isFinite) ? path : undefined;
        const key = `${matrixKey(state.ctm)}|${pathKey}`;
        if (STROKES.has(operator)) record(state.stroke, box, `S|${state.strokeKey}|${key}`);
        if (FILLS.has(operator)) record(state.fill, box, `F|${state.fillKey}|${key}`);
        endPath();
      } else if (operator === 'BT') {
        text = line = IDENTITY;
        chain = '';
      } else if (operator === 'Tf') {
        state.size = numbers(operands, 1)?.[0] ?? state.size;
        const name = (operands[operands.length - 2] as { name?: string } | undefined)?.name;
        const font = name ? resources?.lookupMaybe(PDFName.of('Font'), PDFDict)?.get(PDFName.of(name)) : undefined;
        state.font = font instanceof PDFRef ? `${font.objectNumber}.${font.generationNumber}` : '';
      } else if (operator === 'gs') state.font = ''; // (A named state may set the font: which, is not followed.)
      else if (operator === 'TL') state.leading = numbers(operands, 1)?.[0] ?? state.leading;
      else if (operator === 'Tc') state.charSpace = numbers(operands, 1)?.[0] ?? state.charSpace;
      else if (operator === 'Tw') state.wordSpace = numbers(operands, 1)?.[0] ?? state.wordSpace;
      else if (operator === 'Tz') state.stretch = numbers(operands, 1)?.[0] ?? state.stretch;
      else if (operator === 'Ts') state.rise = numbers(operands, 1)?.[0] ?? state.rise;
      else if (operator === 'Tm') {
        const m = numbers(operands, 6);
        if (m) text = line = m as Matrix;
        chain = '';
      } else if (operator === 'Td' || operator === 'TD') {
        const m = numbers(operands, 2);
        if (m) {
          if (operator === 'TD') state.leading = -m[1]!;
          nextLine(m[0]!, m[1]!);
        } else chain = CHAIN_LOST;
      } else if (operator === 'T*') nextLine(0, -state.leading);
      else if (SHOWS_TEXT.has(operator)) {
        if (operator !== 'Tj' && operator !== 'TJ') nextLine(0, -state.leading);
        if (operator === '"') {
          const spacing = operands.slice(0, 2);
          if (typeof spacing[0] === 'number' && typeof spacing[1] === 'number') [state.wordSpace, state.charSpace] = [spacing[0], spacing[1]];
          else chain = CHAIN_LOST;
        }
        const toPage = combine(text, state.ctm);
        const height = Math.abs(state.size) * Math.hypot(toPage[2], toPage[3]);
        facts.lines.push({ x: toPage[4], bottom: toPage[5] - 0.3 * height, top: toPage[5] + height });
        if (!wanted.bands) continue;
        // Where this piece begins depends on every piece shown before it on its line: the key holds them all.
        if (chain !== CHAIN_LOST) chain += `${state.font} ${state.size} ${state.charSpace} ${state.wordSpace} ${state.stretch} ${state.rise} ${latin.decode(whole.subarray(start, to))}\n`;
        if (chain.length > CHAIN_LIMIT) chain = CHAIN_LOST;
        const level = Math.abs(toPage[1]) < 1e-9;
        const y = level ? toPage[5] + toPage[3] * state.rise : undefined;
        if (y !== undefined && !(y > wanted.bands.top - height - 4 || y < wanted.bands.bottom + 0.5 * height + 4)) continue;
        const plain = state.fillSpace === 'plain' && state.fill.length === 6;
        facts.shown.push({ colour: plain ? state.fill : UNSURE, y, size: height, key: level && plain && state.font && chain !== CHAIN_LOST ? `${matrixKey(toPage)}|${state.fillKey}|${chain}` : undefined });
      } else if (operator === 'Do') {
        // Drawing that is kept apart and used by name: read it too, in place.
        const name = (operands[operands.length - 1] as { name?: string } | undefined)?.name;
        const xObjects = resources?.lookupMaybe(PDFName.of('XObject'), PDFDict);
        const target = name && xObjects ? xObjects.lookup(PDFName.of(name)) : undefined;
        if (!(target instanceof PDFRawStream) || target.dict.lookup(PDFName.of('Subtype')) !== PDFName.of('Form')) continue;
        if (depthLeft === 0 || seen.has(target)) {
          record(UNSURE, undefined, '');
          continue;
        }
        seen.add(target);
        const matrix = target.dict.lookupMaybe(PDFName.of('Matrix'), PDFArray)?.asArray().map((one) => (one instanceof PDFNumber ? one.asNumber() : NaN));
        const placed = matrix && matrix.length === 6 && matrix.every((one) => Number.isFinite(one)) ? combine(matrix as Matrix, state.ctm) : state.ctm;
        // (A form is drawn in the state the page is in: its colours and its type carry over.)
        run([decodePDFRawStream(target).decode()], target.dict.lookupMaybe(PDFName.of('Resources'), PDFDict) ?? resources, { ...state, ctm: placed }, depthLeft - 1);
        seen.delete(target);
      }
    }
  };

  const start: State = { fill: '000000', stroke: '000000', fillSpace: 'plain', strokeSpace: 'plain', fillKey: '', strokeKey: '', ctm: IDENTITY, font: '', size: 0, leading: 0, charSpace: 0, wordSpace: 0, stretch: 100, rise: 0 };
  run(streamBytes(page.node.get(PDFName.of('Contents')), document), page.node.Resources(), start, 8);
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
 * How far in from the top and the bottom edge of a page the main text begins, in points: the smallest top and
 * bottom margin of any section of the redline's Word file. Undefined when the file does not say (every mark is
 * then taken as the main text's).
 */
async function marginsIn(staticRedline: Uint8Array): Promise<{ top: number; bottom: number } | undefined> {
  let xml: string;
  try {
    const part = (await unzip(staticRedline)).get('word/document.xml');
    if (!part) return undefined;
    xml = new TextDecoder().decode(part);
  } catch {
    return undefined;
  }
  const sections = xml.match(/<w:sectPr[\s>/]/g)?.length ?? 0;
  const stated = xml.match(/<w:pgMar\s[^>]*>/g) ?? [];
  // Every section must state its margins, or none is relied on.
  if (sections === 0 || stated.length !== sections) return undefined;
  let [top, bottom] = [Infinity, Infinity];
  for (const one of stated) {
    const [t, b] = [/\sw:top="(-?\d+)"/.exec(one)?.[1], /\sw:bottom="(-?\d+)"/.exec(one)?.[1]];
    if (t === undefined || b === undefined) return undefined;
    top = Math.min(top, Math.abs(Number(t)) / 20);
    bottom = Math.min(bottom, Math.abs(Number(b)) / 20);
  }
  return top > 0 && bottom > 0 ? { top, bottom } : undefined;
}

/** A mark counts as a header's or footer's only when it is this far (points) inside the margin: the Checker draws the line at the margin itself. */
const INSIDE = 2;

/**
 * Cut the changed-pages PDF from the full one. When no page after the cover holds a mark, the file holds the
 * cover page alone and says so: the Checker can then confirm that there was nothing to keep, and the page tells
 * the user so instead of offering the file.
 *
 * `staticRedline` is the Word file the PDF was made from. With it, a change in a running header or footer keeps
 * the first page it appears on and not every page; without it, every page with a mark is kept.
 */
export async function makeChangedPagesPdf(pdf: Uint8Array, staticRedline?: Uint8Array): Promise<ChangedPages> {
  let source: PDFDocument;
  try {
    source = await PDFDocument.load(pdf, { updateMetadata: false });
  } catch {
    throw new ChangedPagesError('the PDF could not be opened');
  }
  const pages = source.getPages();
  const total = pages.length;
  if (total === 0) throw new ChangedPagesError('the PDF has no pages');
  const margins = staticRedline ? await marginsIn(staticRedline) : undefined;

  // The cover page shows the redline's own marks in its legend: those are the colours this redline uses.
  // (If the legend's three are not all found there, every colour a mark can have is looked for.)
  let coverFacts: PageFacts;
  try {
    coverFacts = readPage(pages[0]!, source, { colour: () => true });
  } catch {
    coverFacts = { painted: new Set(), lines: [], paints: [], shown: [] };
  }
  const onCover = LINE_COLORS.filter((colour) => [...coverFacts.painted].some((painted) => near(painted, colour)));
  const shows = (...colours: string[]): boolean => colours.some((colour) => onCover.includes(colour));
  const lineColours = shows(INSERTED_COLOR.standard, INSERTED_COLOR.alternative) && shows(DELETED_COLOR.standard, DELETED_COLOR.alternative) && shows(MOVED_COLOR) ? onCover : LINE_COLORS;
  const isLineColour = (colour: string): boolean => lineColours.some((one) => near(colour, one));
  const isShading = (colour: string): boolean => near(colour, FORMAT_CHANGE_FILL);
  const isMark = (colour: string): boolean => colour === UNSURE || isShading(colour) || isLineColour(colour);

  /** The marks earlier pages drew in their margins, and the text that stood on those marks' lines. */
  const marksShown = new Set<string>();
  const textShown = new Set<string>();
  const kept = [1];
  /** Was a page left out that has marks on it (all of them a header's or footer's, shown before)? */
  let once = false;
  for (let index = 1; index < total; index++) {
    const page = pages[index]!;
    // The margins are relied on only for a plain page: one box, measured in points.
    const [media, crop] = [page.getMediaBox(), page.getCropBox()];
    const plainPage = media.x === crop.x && media.y === crop.y && media.width === crop.width && media.height === crop.height && !page.node.has(PDFName.of('UserUnit'));
    const bands = margins && plainPage && margins.top + margins.bottom < media.height ? { top: media.y + media.height - margins.top, bottom: media.y + margins.bottom } : undefined;
    let facts: PageFacts;
    try {
      facts = readPage(page, source, { colour: isMark, bands });
    } catch {
      // A page that cannot be read is kept.
      kept.push(index + 1);
      continue;
    }
    if (facts.paints.length === 0) continue;
    const running = facts.paints.filter((paint): paint is Paint & { box: Box } => !!bands && paint.colour !== UNSURE && !!paint.box && (paint.box.y1 > bands.top + INSIDE || paint.box.y2 < bands.bottom - INSIDE));
    /** The text that a mark in the margin is drawn on: text in a mark's colour on its line, and any text on a shaded line. Generously. */
    const marked = facts.shown.filter((text) => {
      const coloured = text.colour.length !== 6 || isLineColour(text.colour);
      const y = text.y;
      if (y === undefined) return coloured || running.some((paint) => isShading(paint.colour));
      return running.some((paint) => (coloured && y >= paint.box.y1 - text.size - INSIDE && y <= paint.box.y2 + 0.5 * text.size + INSIDE) || (isShading(paint.colour) && y >= paint.box.y1 - 0.5 * text.size - INSIDE && y <= paint.box.y2 + 0.2 * text.size + INSIDE));
    });
    // A mark in the main text keeps the page. So does a mark in the margin, or text on its line, that no earlier page showed.
    const keep = running.length < facts.paints.length || running.some((paint) => !marksShown.has(paint.key)) || marked.some((text) => text.key === undefined || !textShown.has(text.key));
    if (keep) kept.push(index + 1);
    else once = true;
    for (const paint of running) marksShown.add(paint.key);
    for (const text of marked) if (text.key !== undefined) textShown.add(text.key);
  }

  for (const n of kept) keepOnlyWebLinks(pages[n - 1]!);
  const out = await PDFDocument.create();
  for (const page of await out.copyPages(source, kept.map((n) => n - 1))) out.addPage(page);
  out.setTitle('Redline: changed pages only');

  // The line on the cover page, in the widest clear band of the page (under the cover's own text, as a rule).
  const cover = out.getPage(0);
  const font = await out.embedFont(StandardFonts.Helvetica);
  const { width, height } = cover.getSize();
  const left = Math.max(36, Math.min(144, Math.min(...coverFacts.lines.map((one) => one.x).filter((x) => x >= 0 && x < width / 2), 72)));
  const widthOf = (text: string): number => font.widthOfTextAtSize(text, NOTE_SIZE);
  let lines = wrap(coverNote(kept, total, once), widthOf, width - 2 * left);
  if (lines.length > NOTE_MAX_LINES) lines = wrap(coverNoteShort(kept, total, once), widthOf, width - 2 * left);
  const need = lines.length * NOTE_LEADING + 16;
  // Clear bands: between the lines of text (and whatever else the cover draws, a pale background apart), from the head of the page to its foot.
  const pale = (colour: string): boolean => colour.length === 6 && [0, 2, 4].every((i) => parseInt(colour.slice(i, i + 2), 16) >= 0xe0);
  const drawn = coverFacts.paints.filter((paint) => paint.box && !pale(paint.colour)).map((paint) => ({ x: paint.box!.x1, bottom: paint.box!.y1 - 2, top: paint.box!.y2 + 2 }));
  const taken = [...coverFacts.lines, ...drawn].filter((one) => one.top > 0 && one.bottom < height).sort((a, b) => b.top - a.top);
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
