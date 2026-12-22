/**
 * The Checker's reading of a PDF: every visible character, in the order the
 * file draws it, with the colour it is drawn in and the place on the page
 * where it is drawn; every thin straight line (the strokes of an underline
 * or a strikethrough); and every line, filled shape and picture. Uses PDF.js (Mozilla's PDF reader), which
 * the Producer does not use.
 */
import * as pdfjs from 'pdfjs-dist/legacy/build/pdf.mjs';
import * as pdfWorker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';

// Run PDF.js's parser in this thread: the Checker already lives in its own
// Web Worker (and in Node for the tests), so no second worker is started.
(globalThis as unknown as { pdfjsWorker: unknown }).pdfjsWorker = pdfWorker;

export interface PdfChar {
  /** One character (never white space). */
  c: string;
  /** Fill colour as upper-case RRGGBB, or '?' when it is not a plain colour. */
  color: string;
  /** Page number, from 1. */
  page: number;
  /** Where the character starts on its baseline, in points from the left and from the bottom of the page. */
  x: number;
  y: number;
  /** How wide it is drawn, and the size of its type, in points. */
  width: number;
  size: number;
  /** Set when the file marks the character as page furniture (a header, a footer, a repeated table heading), not document content. */
  artifact: boolean;
  /** Set when the file's own structure says the character is part of a list label or a note's number (not of the text). */
  label?: boolean;
  /** Set when the file's own structure says the character is inside a footnote or endnote. */
  note?: boolean;
  /**
   * Which table cell the file's own structure puts the character in: a number that is the same for every character
   * of one cell on one page, and 0 for a character in no cell. Absent when the file does not describe its structure.
   */
  cell?: number;
}

/** A thin horizontal line or bar drawn on a page: an underline, a strikethrough, a border, a rule. */
export interface PdfRule {
  page: number;
  /** From `x1` to `x2`, at height `y` (its middle), `thickness` thick: all in points, measured as for characters. */
  x1: number;
  x2: number;
  y: number;
  thickness: number;
  color: string;
}

/** Anything a page paints that is not text: a line, a filled shape (a rule, a border, shading), a picture. */
export interface PdfShape {
  page: number;
  /** 'line': a stroked path. 'fill': a filled one. 'picture': an image. 'shading': a blend of colours. */
  kind: 'line' | 'fill' | 'picture' | 'shading';
  /** The box it is drawn in, in points from the left and from the bottom of the page. */
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  /** Its colour as upper-case RRGGBB; '?' when it is not one plain colour (a pattern, a picture, a blend). */
  color: string;
}

export interface PdfReading {
  pages: number;
  chars: PdfChar[];
  rules: PdfRule[];
  /** Every line, filled shape and picture, in the order the file paints them. (`rules` are the thin level ones among the lines and fills.) */
  shapes: PdfShape[];
  /** The width and height of each page, in points. */
  sizes: [number, number][];
  /** Where each page's bottom-left corner stands in the coordinates its characters and shapes are given in (0, 0 as a rule). */
  origins: [number, number][];
  /** Count of non-blank characters drawn with text rendering mode 3 (invisible OCR layer) per 0-based page index. */
  invisibleCharCounts?: number[];
}

/** A node of a PDF's own description of its structure, as PDF.js hands it over. */
interface StructNode {
  type?: string;
  role?: string;
  id?: string;
  children?: StructNode[];
}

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
const numbers = (values: unknown[]): number[] | undefined => (values.every((v) => typeof v === 'number') ? (values as number[]) : undefined);

export class PdfError extends Error {}

const hex = (n: number): string => Math.max(0, Math.min(255, Math.round(n))).toString(16).padStart(2, '0').toUpperCase();

const isHexString = (value: unknown): value is string => typeof value === 'string' && /^#[0-9a-f]{6}$/i.test(value);
const areFiniteNumbers = (args: unknown[]): args is number[] => args.length > 0 && args.every((v) => typeof v === 'number' && Number.isFinite(v));

const rgbHex = (r: number, g: number, b: number): string => {
  const scale = Math.max(r, g, b) <= 1 && Math.min(r, g, b) >= 0 ? 255 : 1;
  return hex(r * scale) + hex(g * scale) + hex(b * scale);
};

const grayHex = (gray: number): string => {
  const channel = hex(gray >= 0 && gray <= 1 ? gray * 255 : gray);
  return channel + channel + channel;
};

const cmykHex = (c: number, m: number, y: number, k: number): string => {
  const r = 255 * (1 - c) * (1 - k);
  const g = 255 * (1 - m) * (1 - k);
  const b = 255 * (1 - y) * (1 - k);
  return hex(r) + hex(g) + hex(b);
};

/** Parse a PDF.js colour operator's operands into a 6-digit uppercase RGB hex string, or '?' when unknown/patterned. */
export function parsePdfColour(kind: 'rgb' | 'gray' | 'cmyk' | 'pattern', args: unknown[]): string {
  if (typeof args[0] === 'string') return isHexString(args[0]) ? args[0].slice(1).toUpperCase() : '?';
  if (!areFiniteNumbers(args)) return '?';
  if (kind === 'rgb') return args.length === 3 ? rgbHex(args[0]!, args[1]!, args[2]!) : '?';
  if (kind === 'gray') return args.length === 1 ? grayHex(args[0]!) : '?';
  if (kind === 'cmyk') return args.length === 4 ? cmykHex(args[0]!, args[1]!, args[2]!, args[3]!) : '?';
  if (args.length === 1) return grayHex(args[0]!);
  if (args.length === 3) return rgbHex(args[0]!, args[1]!, args[2]!);
  if (args.length === 4) return cmykHex(args[0]!, args[1]!, args[2]!, args[3]!);
  return '?';
}

/** Characters that take no ink: spaces of every kind and invisible joiners. */
export const isBlank = (c: string): boolean => /[\s ­​-‍⁠﻿]/.test(c);

/** A paragraph or a heading. */
const PARAGRAPH = /^(P|H\d*)$/;
/** Structure that only groups other structure (not a piece of text itself). */
const GROUPING = new Set(['Document', 'Root', 'Part', 'Art', 'Sect', 'Div', 'NonStruct', 'DocumentFragment']);

/**
 * A page's pieces in the order a reader takes them. The file's structure lists them in reading order, except
 * what floats: a heading set in a frame beside the text, a text box. The file lists a floating piece where the
 * program keeps it (often before everything else on the page), not where it stands. A reader meets it where it
 * stands. So: the blocks whose tops run down the page in the listed order are the flow of the text; a block
 * that breaks that run is taken as floating and is read where its top stands among the flow.
 *
 * Only a page that is mostly flow is treated so. Where much of a page breaks the run (text in columns, say), the
 * listed order is kept as it is.
 */
function inReadingOrder<T extends { piece: number; block: number }>(order: T[], charsOf: (piece: number) => PdfChar[]): T[] {
  const blocks: { id: number; entries: T[]; top: number; size: number }[] = [];
  for (const entry of order) {
    let block = blocks[blocks.length - 1];
    if (!block || block.id !== entry.block) blocks.push((block = { id: entry.block, entries: [], top: -Infinity, size: 0 }));
    block.entries.push(entry);
    for (const char of charsOf(entry.piece)) {
      block.top = Math.max(block.top, char.y);
      block.size++;
    }
  }
  const drawn = blocks.filter((block) => block.size > 0);
  if (drawn.length < 2) return order;
  // The longest run of blocks, in the listed order, each beginning no higher than the one before it (heaviest by text).
  const best: number[] = drawn.map((block) => block.size);
  const from: number[] = drawn.map(() => -1);
  for (let i = 0; i < drawn.length; i++) {
    for (let j = 0; j < i; j++) {
      if (drawn[j]!.top >= drawn[i]!.top - 0.5 && best[j]! + drawn[i]!.size > best[i]!) {
        best[i] = best[j]! + drawn[i]!.size;
        from[i] = j;
      }
    }
  }
  let end = 0;
  for (let i = 1; i < drawn.length; i++) if (best[i]! >= best[end]!) end = i;
  const flow = new Set<number>();
  for (let i = end; i >= 0; i = from[i]!) flow.add(i);
  const total = drawn.reduce((sum, block) => sum + block.size, 0);
  if (flow.size === drawn.length || best[end]! < 0.7 * total) return order;
  const result = drawn.filter((_, i) => flow.has(i));
  drawn.forEach((block, i) => {
    if (flow.has(i)) return;
    // Before the first piece of the flow that begins lower than it (after any floating piece already put there).
    let at = result.findIndex((other) => other.top < block.top - 0.5);
    if (at < 0) at = result.length;
    result.splice(at, 0, block);
  });
  const undrawn = blocks.filter((block) => block.size === 0);
  return [...result, ...undrawn].flatMap((block) => block.entries);
}

export async function readPdf(bytes: Uint8Array): Promise<PdfReading> {
  const limit = Math.min(bytes.length, 1024);
  let hasHeader = false;
  for (let i = 0; i <= limit - 5; i++) {
    if (
      bytes[i] === 0x25 &&
      bytes[i + 1] === 0x50 &&
      bytes[i + 2] === 0x44 &&
      bytes[i + 3] === 0x46 &&
      bytes[i + 4] === 0x2d
    ) {
      hasHeader = true;
      break;
    }
  }
  if (!hasHeader) throw new PdfError('The file is not a PDF.');
  const task = pdfjs.getDocument({ data: bytes.slice(), disableFontFace: true, useSystemFonts: false, verbosity: 0 });
  let document: pdfjs.PDFDocumentProxy;
  try {
    document = await task.promise;
  } catch {
    throw new PdfError('The PDF could not be opened.');
  }
  const OPS = pdfjs.OPS;
  const PICTURES = new Set<number>([OPS.paintImageXObject, OPS.paintImageXObjectRepeat, OPS.paintInlineImageXObject, OPS.paintInlineImageXObjectGroup, OPS.paintImageMaskXObject, OPS.paintImageMaskXObjectGroup, OPS.paintImageMaskXObjectRepeat, OPS.paintSolidColorImageMask]);
  const chars: PdfChar[] = [];
  const rules: PdfRule[] = [];
  const shapes: PdfShape[] = [];
  const sizes: [number, number][] = [];
  const origins: [number, number][] = [];
  const invisibleCharCounts = Array.from({ length: document.numPages }, () => 0);
  let cells = 0;
  try {
    for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber++) {
      const page = await document.getPage(pageNumber);
      sizes.push([page.view[2]! - page.view[0]!, page.view[3]! - page.view[1]!]);
      origins.push([page.view[0]!, page.view[1]!]);
      const list = await page.getOperatorList();
      // The drawing state, as a PDF keeps it: colours, the page transform, and where the next character goes.
      let state = { colour: '000000', stroke: '000000', invisible: false, ctm: IDENTITY, lineWidth: 1, fontSize: 0, charSpacing: 0, wordSpacing: 0, scale: 1, rise: 0, leading: 0, widthUnit: 0.001 };
      const stack: (typeof state)[] = [];
      let textMatrix: Matrix = IDENTITY;
      let [x, y, lineX, lineY] = [0, 0, 0, 0];
      /** How deep the drawing is inside content marked as page furniture (0: document content). */
      let artifact = 0;
      const marks: boolean[] = [];
      /** The piece of marked content being drawn (its number on this page), and the piece each character of the page belongs to. */
      const pieces: (number | undefined)[] = [];
      const pieceOf: (number | undefined)[] = [];
      const pageStart = chars.length;
      const moveText = (dx: number, dy: number): void => {
        x = lineX += dx;
        y = lineY += dy;
      };
      for (let i = 0; i < list.fnArray.length; i++) {
        const fn = list.fnArray[i];
        const args = (list.argsArray[i] ?? []) as unknown[];
        if (fn === OPS.save) stack.push({ ...state });
        else if (fn === OPS.restore) state = stack.pop() ?? state;
        else if (fn === OPS.transform) state.ctm = combine((numbers(args.slice(0, 6)) ?? IDENTITY) as Matrix, state.ctm);
        else if (fn === OPS.paintFormXObjectBegin) {
          stack.push({ ...state });
          const matrix = Array.isArray(args[0]) || ArrayBuffer.isView(args[0]) ? numbers(Array.from(args[0] as ArrayLike<unknown>)) : undefined;
          if (matrix && matrix.length === 6) state.ctm = combine(matrix as Matrix, state.ctm);
        } else if (fn === OPS.paintFormXObjectEnd) state = stack.pop() ?? state;
        else if (fn === OPS.beginMarkedContent || fn === OPS.beginMarkedContentProps) {
          const tag = typeof args[0] === 'string' ? args[0] : (args[0] as { name?: unknown } | null)?.name;
          marks.push(tag === 'Artifact');
          if (tag === 'Artifact') artifact++;
          pieces.push(fn === OPS.beginMarkedContentProps && typeof args[1] === 'number' ? args[1] : pieces[pieces.length - 1]);
        } else if (fn === OPS.endMarkedContent) {
          if (marks.pop()) artifact--;
          pieces.pop();
        } else if (fn === OPS.setFillRGBColor) state.colour = parsePdfColour('rgb', args);
        else if (fn === OPS.setFillGray) state.colour = parsePdfColour('gray', args);
        else if (fn === OPS.setFillCMYKColor) state.colour = parsePdfColour('cmyk', args);
        else if (fn === OPS.setFillColor || fn === OPS.setFillColorN) state.colour = parsePdfColour('pattern', args);
        else if (fn === OPS.setFillTransparent) state.colour = '?';
        else if (fn === OPS.setStrokeRGBColor) state.stroke = parsePdfColour('rgb', args);
        else if (fn === OPS.setStrokeGray) state.stroke = parsePdfColour('gray', args);
        else if (fn === OPS.setStrokeCMYKColor) state.stroke = parsePdfColour('cmyk', args);
        else if (fn === OPS.setStrokeColor || fn === OPS.setStrokeColorN) state.stroke = parsePdfColour('pattern', args);
        else if (fn === OPS.setStrokeTransparent) state.stroke = '?';
        else if (fn === OPS.setLineWidth) state.lineWidth = typeof args[0] === 'number' ? args[0] : state.lineWidth;
        else if (fn === OPS.setTextRenderingMode) state.invisible = args[0] === 3;
        else if (fn === OPS.beginText) {
          textMatrix = IDENTITY;
          [x, y, lineX, lineY] = [0, 0, 0, 0];
        } else if (fn === OPS.setFont) {
          state.fontSize = typeof args[1] === 'number' ? args[1] : state.fontSize;
          // (A font's own units: a thousandth of the type size, except in fonts drawn by the file itself.)
          const font = typeof args[0] === 'string' && page.commonObjs.has(args[0]) ? (page.commonObjs.get(args[0]) as { fontMatrix?: number[] } | null) : null;
          state.widthUnit = font?.fontMatrix?.[0] ?? 0.001;
        } else if (fn === OPS.setCharSpacing) state.charSpacing = Number(args[0]) || 0;
        else if (fn === OPS.setWordSpacing) state.wordSpacing = Number(args[0]) || 0;
        else if (fn === OPS.setHScale) state.scale = (Number(args[0]) || 100) / 100;
        else if (fn === OPS.setTextRise) state.rise = Number(args[0]) || 0;
        else if (fn === OPS.setLeading) state.leading = -(Number(args[0]) || 0);
        else if (fn === OPS.moveText) moveText(Number(args[0]) || 0, Number(args[1]) || 0);
        else if (fn === OPS.setLeadingMoveText) {
          state.leading = Number(args[1]) || 0;
          moveText(Number(args[0]) || 0, Number(args[1]) || 0);
        } else if (fn === OPS.setTextMatrix) {
          const matrix = Array.isArray(args[0]) || ArrayBuffer.isView(args[0]) ? numbers(Array.from(args[0] as ArrayLike<unknown>)) : numbers(args.slice(0, 6));
          textMatrix = matrix && matrix.length === 6 ? (matrix as Matrix) : IDENTITY;
          [x, y, lineX, lineY] = [0, 0, 0, 0];
        } else if (fn === OPS.nextLine) moveText(0, state.leading);
        else if (fn === OPS.showText || fn === OPS.showSpacedText || fn === OPS.nextLineShowText || fn === OPS.nextLineSetSpacingShowText) {
          const glyphs = (Array.isArray(args[0]) ? args[0] : []) as unknown[];
          const toPage = combine(textMatrix, state.ctm);
          // The size the type is really drawn at: the stated size, as the two transforms scale it.
          const size = Math.abs(state.fontSize) * Math.hypot(toPage[2], toPage[3]);
          const stretch = Math.hypot(toPage[0], toPage[1]) * state.scale;
          for (const glyph of glyphs) {
            if (typeof glyph === 'number') {
              x -= (glyph * state.fontSize * state.scale) / 1000;
              continue;
            }
            if (typeof glyph !== 'object' || glyph === null) continue;
            const { unicode, width, isSpace } = glyph as { unicode?: unknown; width?: unknown; isSpace?: unknown };
            const advance = (typeof width === 'number' ? width : 0) * state.fontSize * state.widthUnit + state.charSpacing + (isSpace ? state.wordSpacing : 0);
            if (typeof unicode === 'string') {
              const spelled = [...unicode.normalize('NFKC')].filter((c) => !isBlank(c));
              if (state.invisible) {
                invisibleCharCounts[pageNumber - 1]! += spelled.length;
              } else {
                const [px, py] = [toPage[0] * x + toPage[2] * (y + state.rise) + toPage[4], toPage[1] * x + toPage[3] * (y + state.rise) + toPage[5]];
                // Ligatures and compatibility forms are spelled out, so "ﬁ" compares equal to "fi".
                const each = (((typeof width === 'number' ? width : 0) * state.fontSize * state.widthUnit) / Math.max(1, spelled.length)) * stretch;
                spelled.forEach((c, n) => {
                  chars.push({ c, color: state.colour, page: pageNumber, x: px + n * each, y: py, width: each, size, artifact: artifact > 0 });
                  pieceOf.push(pieces[pieces.length - 1]);
                });
              }
            }
            x += advance * state.scale;
          }
        } else if (fn === OPS.constructPath) {
          // A filled bar or a stroked line that is thin and level: the stroke of an underline or a strikethrough (or a border).
          const paint = args[0];
          const box = ArrayBuffer.isView(args[2]) || Array.isArray(args[2]) ? numbers(Array.from(args[2] as ArrayLike<unknown>)) : undefined;
          const filled = paint === OPS.fill || paint === OPS.eoFill || paint === OPS.fillStroke || paint === OPS.eoFillStroke || paint === OPS.closeFillStroke || paint === OPS.closeEOFillStroke;
          const stroked = paint === OPS.stroke || paint === OPS.closeStroke;
          if (!(filled || stroked)) continue;
          const outlined = stroked || paint === OPS.fillStroke || paint === OPS.eoFillStroke || paint === OPS.closeFillStroke || paint === OPS.closeEOFillStroke;
          const corner = (cx: number, cy: number): [number, number] => [state.ctm[0] * cx + state.ctm[2] * cy + state.ctm[4], state.ctm[1] * cx + state.ctm[3] * cy + state.ctm[5]];
          if (!box || box.length !== 4) {
            // A path whose place is not given is still something the page paints.
            if (filled) shapes.push({ page: pageNumber, kind: 'fill', x1: NaN, y1: NaN, x2: NaN, y2: NaN, color: state.colour });
            if (outlined) shapes.push({ page: pageNumber, kind: 'line', x1: NaN, y1: NaN, x2: NaN, y2: NaN, color: state.stroke });
            continue;
          }
          const [ax, ay] = corner(box[0]!, box[1]!);
          const [bx, by] = corner(box[2]!, box[3]!);
          const placed = { page: pageNumber, x1: Math.min(ax, bx), y1: Math.min(ay, by), x2: Math.max(ax, bx), y2: Math.max(ay, by) };
          if (filled) shapes.push({ ...placed, kind: 'fill', color: state.colour });
          if (outlined) shapes.push({ ...placed, kind: 'line', color: state.stroke });
          const thickness = Math.abs(by - ay) + (stroked ? state.lineWidth * Math.hypot(state.ctm[2], state.ctm[3]) : 0);
          if (Math.abs(bx - ax) >= 1 && thickness <= 3) rules.push({ page: pageNumber, x1: Math.min(ax, bx), x2: Math.max(ax, bx), y: (ay + by) / 2, thickness, color: filled ? state.colour : state.stroke });
        } else if (fn !== undefined && (PICTURES.has(fn) || fn === OPS.shadingFill)) {
          // A picture is drawn in the unit square, as the page transform places it. (A blend fills whatever it is clipped to.)
          const xs = [state.ctm[4], state.ctm[4] + state.ctm[0], state.ctm[4] + state.ctm[2], state.ctm[4] + state.ctm[0] + state.ctm[2]];
          const ys = [state.ctm[5], state.ctm[5] + state.ctm[1], state.ctm[5] + state.ctm[3], state.ctm[5] + state.ctm[1] + state.ctm[3]];
          shapes.push({ page: pageNumber, kind: fn === OPS.shadingFill ? 'shading' : 'picture', x1: Math.min(...xs), y1: Math.min(...ys), x2: Math.max(...xs), y2: Math.max(...ys), color: '?' });
        }
      }
      // The order a reader takes the page in. A PDF draws its text in whatever order suits the program that made
      // it (a table carried over from the page before may be drawn last although it stands at the top). A file
      // that describes its own structure says in which order its pieces are read; where it does, the page's
      // characters are put in that order: the page furniture above the text, the text, the furniture below it.
      // This only decides the order in which the characters are compared. Every character is still compared.
      let tree: StructNode | null = null;
      try {
        tree = (await page.getStructTree()) as StructNode | null;
      } catch {
        tree = null;
      }
      const order: { piece: number; label: boolean; note: boolean; cell: number; block: number }[] = [];
      /** Blocks: the pieces the page's text is made of at its outermost level (a paragraph, a heading, a whole table, a list). */
      let blocks = 0;
      const paragraphs = new Set<number>();
      const walk = (node: StructNode, label: boolean, note: boolean, cell: number, block: number): void => {
        if (node.type === 'content') {
          const piece = /_mc(\d+)$/.exec(node.id ?? '');
          if (piece) order.push({ piece: Number(piece[1]), label, note, cell, block: block || ++blocks });
          return;
        }
        const inside = node.role === 'TD' || node.role === 'TH' ? ++cells : cell;
        // Something anchored to a paragraph (a frame, a table set beside the text) is listed inside that paragraph:
        // outside tables it is a block of its own, since it stands somewhere else on the page.
        const anchored = block !== 0 && cell === 0 && inside === 0 && paragraphs.has(block) && (node.role === 'Div' || node.role === 'Table' || node.role === 'Sect');
        const within = anchored ? ++blocks : block || (GROUPING.has(node.role ?? '') ? 0 : ++blocks);
        if (within !== block && PARAGRAPH.test(node.role ?? '')) paragraphs.add(within);
        for (const inner of node.children ?? []) walk(inner, label || node.role === 'Lbl', note || node.role === 'Note', inside, within);
      };
      if (tree) walk(tree, false, false, 0, 0);
      if (order.length > 0) {
        const mine = chars.splice(pageStart);
        const byPiece = new Map<number, PdfChar[]>();
        const furniture: PdfChar[] = [];
        const loose: PdfChar[] = [];
        /** Furniture drawn in the middle of the text (the dots of a tab leader): kept behind the character it was drawn after. */
        const drawnAfter = new Map<PdfChar, PdfChar[]>();
        let previous: PdfChar | undefined;
        mine.forEach((char, n) => {
          const piece = pieceOf[n];
          if (char.artifact) {
            furniture.push(char);
            if (previous) {
              let list = drawnAfter.get(previous);
              if (!list) drawnAfter.set(previous, (list = []));
              list.push(char);
            }
          } else if (piece === undefined) loose.push(char);
          else {
            let list = byPiece.get(piece);
            if (!list) byPiece.set(piece, (list = []));
            list.push(char);
          }
          if (!char.artifact) previous = char;
        });
        const text: PdfChar[] = [];
        for (const { piece, label, note, cell } of inReadingOrder(order, (piece) => byPiece.get(piece) ?? [])) {
          for (const char of byPiece.get(piece) ?? []) {
            if (label) char.label = true;
            if (note) char.note = true;
            char.cell = cell;
            text.push(char);
          }
          byPiece.delete(piece);
        }
        // (Content the structure does not mention is kept, after the rest: it will have to be accounted for like everything else.)
        for (const rest of byPiece.values()) text.push(...rest);
        text.push(...loose);
        const heights = text.map((char) => char.y);
        const [top, bottom] = heights.length > 0 ? [Math.max(...heights), Math.min(...heights)] : [page.view[3]! / 2, page.view[3]! / 2];
        const within = (char: PdfChar): boolean => char.y <= top && char.y >= bottom;
        const placed = new Set<PdfChar>();
        const body: PdfChar[] = [];
        for (const char of text) {
          body.push(char);
          for (const dots of drawnAfter.get(char) ?? []) {
            if (!within(dots)) continue;
            body.push(dots);
            placed.add(dots);
          }
        }
        // (Furniture within the text that was drawn before any of the page's text, a table's repeated heading row for one, comes first.)
        chars.push(...furniture.filter((char) => char.y > top), ...furniture.filter((char) => within(char) && !placed.has(char)), ...body, ...furniture.filter((char) => char.y < bottom));
      }
      page.cleanup();
    }
  } catch (error) {
    if (error instanceof PdfError) throw error;
    throw new PdfError('The PDF could not be read.');
  } finally {
    await task.destroy();
  }
  return { pages: document.numPages, chars, rules, shapes, sizes, origins, invisibleCharCounts };
}
