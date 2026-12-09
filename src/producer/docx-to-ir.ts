/**
 * Producer: project a `.docx` upload into the Rust core's `CanonicalDoc` IR
 * while reusing Redline's proven OOXML revision acceptance, style cascade,
 * and automatic clause numbering helpers.
 */
import { NS } from '../common/namespaces';
import { unzip, type ZipEntries } from '../common/zip';
import { acceptTrackedChangesInFiles } from './accept-changes';
import { BIT, isWord, kid, kids, NumberCounter, parse, shownText, StyleSheet } from './original-reader';
import type { BlockKind, CanonicalDoc, IrBlock, IrToken } from './pdf-protocol';

type El = Element;

const W = NS.w;
const MC = NS.mc;
const DOCX_FONT_SIZE = 11;
const decoder = new TextDecoder();

interface TextPiece {
  text: string;
  bold: boolean;
  italic: boolean;
  caps: boolean;
}

interface CharWithMeta {
  ch: string;
  bold: boolean;
  italic: boolean;
  caps: boolean;
}

const DROPPED_CHARS = new Set(['\u00AD', '\u200B', '\u200C', '\u200D', '\uFEFF']);
const SPACE_CHARS = new Set(['\u00A0', '\u2007', '\u202F', '\u2009']);
const SINGLE_QUOTE_CHARS = new Set(['\u2018', '\u2019', '\u201B', '\u2032']);
const DOUBLE_QUOTE_CHARS = new Set(['\u201C', '\u201D', '\u201F', '\u2033']);
const DASH_CHARS = new Set(['\u2013', '\u2014', '\u2212']);
const LIGATURES: Record<string, string> = {
  '\uFB00': 'ff',
  '\uFB01': 'fi',
  '\uFB02': 'fl',
  '\uFB03': 'ffi',
  '\uFB04': 'ffl',
};

const isWhitespace = (ch: string): boolean => /\s/.test(ch);
const isAsciiDigit = (ch: string): boolean => ch >= '0' && ch <= '9';
const isAlphanumeric = (ch: string): boolean => /^[\p{L}\p{N}]$/u.test(ch);
const isWordChar = (ch: string): boolean => isAlphanumeric(ch) || ch === '_';
const isAlphabetic = (ch: string): boolean => /^\p{Alphabetic}$/u.test(ch);
const isUppercase = (ch: string): boolean => /^\p{Uppercase}$/u.test(ch);

function isAllCapsWord(tok: string): boolean {
  let alphaCount = 0;
  for (const ch of tok) {
    if (isAlphabetic(ch)) {
      if (!isUppercase(ch)) return false;
      alphaCount += 1;
    }
  }
  return alphaCount >= 2;
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function findPart(files: ZipEntries, wanted: string): string | undefined {
  if (files.has(wanted)) return wanted;
  const lower = wanted.toLowerCase();
  for (const name of files.keys()) {
    if (name.toLowerCase() === lower) return name;
  }
  return undefined;
}

function resolveTarget(folder: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const out: string[] = [];
  for (const piece of (folder + target).split('/')) {
    if (piece === '..') out.pop();
    else if (piece !== '.' && piece !== '') out.push(piece);
  }
  return out.join('/');
}

function resolveDocRelatedParts(
  files: ZipEntries,
  documentPath: string,
): { stylesPath?: string; numberingPath?: string; footnotesPath?: string; endnotesPath?: string } {
  const slash = documentPath.lastIndexOf('/');
  const folder = slash >= 0 ? documentPath.slice(0, slash + 1) : '';
  const base = slash >= 0 ? documentPath.slice(slash + 1) : documentPath;
  const relsPath = findPart(files, `${folder}_rels/${base}.rels`);

  let stylesPath: string | undefined;
  let numberingPath: string | undefined;
  let footnotesPath: string | undefined;
  let endnotesPath: string | undefined;

  if (relsPath) {
    const relsRoot = parse(decoder.decode(files.get(relsPath)!));
    for (const rel of kids(relsRoot)) {
      if (rel.localName !== 'Relationship') continue;
      if (rel.getAttribute('TargetMode') === 'External') continue;
      const type = rel.getAttribute('Type') ?? '';
      const target = rel.getAttribute('Target') ?? '';
      if (!target) continue;
      const resolved = findPart(files, resolveTarget(folder, target));
      if (!resolved) continue;
      if (type.endsWith('/styles')) stylesPath ??= resolved;
      else if (type.endsWith('/numbering')) numberingPath ??= resolved;
      else if (type.endsWith('/footnotes')) footnotesPath ??= resolved;
      else if (type.endsWith('/endnotes')) endnotesPath ??= resolved;
    }
  }

  return {
    stylesPath: stylesPath ?? findPart(files, `${folder}styles.xml`) ?? findPart(files, 'word/styles.xml'),
    numberingPath: numberingPath ?? findPart(files, `${folder}numbering.xml`) ?? findPart(files, 'word/numbering.xml'),
    footnotesPath: footnotesPath ?? findPart(files, `${folder}footnotes.xml`) ?? findPart(files, 'word/footnotes.xml'),
    endnotesPath: endnotesPath ?? findPart(files, `${folder}endnotes.xml`) ?? findPart(files, 'word/endnotes.xml'),
  };
}

function firstMcBranch(alternateContent: El): El | undefined {
  return kids(alternateContent).find((c) => c.namespaceURI === MC);
}

function readHeadingLevels(stylesXml: string | undefined): Map<string, number> {
  const result = new Map<string, number>();
  if (!stylesXml) return result;

  interface StyleMeta {
    basedOn?: string;
    directLevel?: number;
  }

  const byId = new Map<string, StyleMeta>();
  for (const node of kids(parse(stylesXml))) {
    if (!isWord(node, 'style')) continue;
    const type = node.getAttributeNS(W, 'type') ?? 'paragraph';
    if (type !== 'paragraph') continue;
    const styleId = node.getAttributeNS(W, 'styleId') ?? '';
    if (!styleId) continue;

    const nameVal = kid(node, 'name')?.getAttributeNS(W, 'val') ?? undefined;
    const basedOn = kid(node, 'basedOn')?.getAttributeNS(W, 'val') ?? undefined;
    const outlineStr = kid(kid(node, 'pPr'), 'outlineLvl')?.getAttributeNS(W, 'val') ?? undefined;

    let directLevel: number | undefined;
    const nameMatch = nameVal ? /^heading\s*([1-9])$/i.exec(nameVal.trim()) : null;
    const idMatch = /^heading\s*([1-9])$/i.exec(styleId.trim());
    if (nameMatch) {
      directLevel = parseInt(nameMatch[1]!, 10);
    } else if (idMatch) {
      directLevel = parseInt(idMatch[1]!, 10);
    } else if (outlineStr !== undefined) {
      const parsed = parseInt(outlineStr, 10);
      if (Number.isInteger(parsed) && parsed >= 0 && parsed <= 5) {
        directLevel = parsed + 1;
      }
    }
    byId.set(styleId, { basedOn, directLevel });
  }

  const resolve = (id: string, seen = new Set<string>()): number | undefined => {
    if (seen.has(id)) return undefined;
    seen.add(id);
    const meta = byId.get(id);
    if (!meta) return undefined;
    if (meta.directLevel !== undefined) return meta.directLevel;
    return meta.basedOn ? resolve(meta.basedOn, seen) : undefined;
  };

  for (const id of byId.keys()) {
    const level = resolve(id);
    if (level !== undefined) result.set(id, level);
  }
  return result;
}

function paragraphHeadingLevel(paragraph: El, headingLevels: Map<string, number>): number | null {
  const pPr = kid(paragraph, 'pPr');
  const pStyle = kid(pPr, 'pStyle')?.getAttributeNS(W, 'val') ?? undefined;
  if (pStyle) {
    const fromSheet = headingLevels.get(pStyle);
    if (fromSheet !== undefined) return fromSheet;
    const direct = /^heading\s*([1-9])$/i.exec(pStyle.trim());
    if (direct) return parseInt(direct[1]!, 10);
  }
  const outlineStr = kid(pPr, 'outlineLvl')?.getAttributeNS(W, 'val') ?? undefined;
  if (outlineStr !== undefined) {
    const parsed = parseInt(outlineStr, 10);
    if (Number.isInteger(parsed) && parsed >= 0 && parsed <= 5) {
      return parsed + 1;
    }
  }
  return null;
}

/**
 * Normalize OOXML pieces into codepoints matching `crates/redline-pdf-core/src/ir.rs::split_legal_tokens`
 * while preserving each codepoint's resolved `bold`, `italic`, and `caps` flags.
 */
function tokenizePieces(pieces: TextPiece[]): IrToken[] {
  const rawChars: CharWithMeta[] = [];
  for (const piece of pieces) {
    for (const ch of piece.text) {
      if (DROPPED_CHARS.has(ch)) continue;
      if (SPACE_CHARS.has(ch)) {
        rawChars.push({ ch: ' ', bold: piece.bold, italic: piece.italic, caps: piece.caps });
      } else if (SINGLE_QUOTE_CHARS.has(ch)) {
        rawChars.push({ ch: '\'', bold: piece.bold, italic: piece.italic, caps: piece.caps });
      } else if (DOUBLE_QUOTE_CHARS.has(ch)) {
        rawChars.push({ ch: '"', bold: piece.bold, italic: piece.italic, caps: piece.caps });
      } else if (DASH_CHARS.has(ch)) {
        rawChars.push({ ch: '-', bold: piece.bold, italic: piece.italic, caps: piece.caps });
      } else if (ch in LIGATURES) {
        for (const expanded of LIGATURES[ch]!) {
          rawChars.push({ ch: expanded, bold: piece.bold, italic: piece.italic, caps: piece.caps });
        }
      } else {
        rawChars.push({ ch, bold: piece.bold, italic: piece.italic, caps: piece.caps });
      }
    }
  }

  let start = 0;
  while (start < rawChars.length && isWhitespace(rawChars[start]!.ch)) start += 1;
  let end = rawChars.length;
  while (end > start && isWhitespace(rawChars[end - 1]!.ch)) end -= 1;
  const chars = rawChars.slice(start, end);
  if (chars.length === 0) return [];

  const tokens: IrToken[] = [];
  const emitSlice = (s: number, e: number): void => {
    const slice = chars.slice(s, e);
    const raw = slice.map((m) => m.ch).join('');
    let boldCount = 0;
    let italicCount = 0;
    let alphaCount = 0;
    let capsAlphaCount = 0;
    for (const m of slice) {
      if (m.bold) boldCount += 1;
      if (m.italic) italicCount += 1;
      if (isAlphabetic(m.ch)) {
        alphaCount += 1;
        if (m.caps) capsAlphaCount += 1;
      }
    }
    const bold = boldCount * 2 >= slice.length;
    const italic = italicCount * 2 >= slice.length;
    const hasCapsStyle = alphaCount > 0 && capsAlphaCount * 2 >= alphaCount;
    tokens.push({
      raw,
      norm: raw.toLowerCase(),
      page: 1,
      x: 0,
      y: 0,
      w: 0,
      h: 0,
      font_size: DOCX_FONT_SIZE,
      bold,
      italic,
      caps: hasCapsStyle || isAllCapsWord(raw),
      source: 'Docx',
      confidence: 1,
    });
  };

  let i = 0;
  while (i < chars.length) {
    const ch = chars[i]!.ch;
    if (isWhitespace(ch)) {
      i += 1;
      continue;
    }
    if (isAsciiDigit(ch)) {
      let j = i + 1;
      while (j < chars.length) {
        const c = chars[j]!.ch;
        if (isAsciiDigit(c)) {
          j += 1;
        } else if ((c === ',' || c === '.') && j + 1 < chars.length && isAsciiDigit(chars[j + 1]!.ch)) {
          j += 1;
        } else {
          break;
        }
      }
      while (j < chars.length && isAlphanumeric(chars[j]!.ch)) {
        j += 1;
      }
      emitSlice(i, j);
      i = j;
      continue;
    }
    if (isWordChar(ch)) {
      let j = i + 1;
      while (j < chars.length) {
        const c = chars[j]!.ch;
        if (isWordChar(c)) {
          j += 1;
        } else if ((c === '\'' || c === '-' || c === '\u2019') && j + 1 < chars.length && isWordChar(chars[j + 1]!.ch)) {
          j += 1;
        } else {
          break;
        }
      }
      emitSlice(i, j);
      i = j;
      continue;
    }
    emitSlice(i, i + 1);
    i += 1;
  }

  return tokens;
}

function collectEmbeddedTextBoxes(node: El, out: El[]): void {
  for (const child of kids(node)) {
    if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
      const firstBranch = firstMcBranch(child);
      if (firstBranch) collectEmbeddedTextBoxes(firstBranch, out);
      continue;
    }
    if (isWord(child, 'txbxContent')) {
      out.push(child);
      continue;
    }
    if (isWord(child, 'p') || isWord(child, 'tbl')) continue;
    collectEmbeddedTextBoxes(child, out);
  }
}

function collectNoteRefs(node: El, footnoteIds: Map<string, string>, endnoteIds: Map<string, string>): void {
  for (const child of kids(node)) {
    if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
      const firstBranch = firstMcBranch(child);
      if (firstBranch) collectNoteRefs(firstBranch, footnoteIds, endnoteIds);
      continue;
    }
    if (isWord(child)) {
      const name = child.localName;
      if (name === 'del' || name === 'moveFrom') continue;
      if (name === 'footnoteReference') {
        const id = child.getAttributeNS(W, 'id') ?? '';
        if (id && !footnoteIds.has(id) && (!/^-?\d+$/.test(id) || Number(id) > 0)) {
          footnoteIds.set(id, String(footnoteIds.size + 1));
        }
        continue;
      }
      if (name === 'endnoteReference') {
        const id = child.getAttributeNS(W, 'id') ?? '';
        if (id && !endnoteIds.has(id) && (!/^-?\d+$/.test(id) || Number(id) > 0)) {
          endnoteIds.set(id, String(endnoteIds.size + 1));
        }
        continue;
      }
    }
    collectNoteRefs(child, footnoteIds, endnoteIds);
  }
}

interface ExtractionContext {
  styles: StyleSheet;
  headingLevels: Map<string, number>;
}

function extractParagraphTokens(
  paragraph: El,
  ctx: ExtractionContext,
  counter: NumberCounter,
  noteDisplayId?: string,
): { tokens: IrToken[]; sawNoteRef: boolean } {
  const pieces: TextPiece[] = [];
  let sawNoteRef = false;

  const walkRuns = (node: El): void => {
    for (const child of kids(node)) {
      if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
        const firstBranch = firstMcBranch(child);
        if (firstBranch) walkRuns(firstBranch);
        continue;
      }
      if (!isWord(child)) continue;
      const name = child.localName!;
      if (
        name === 'pPr' ||
        name === 'rPr' ||
        name === 'p' ||
        name === 'tbl' ||
        name === 'txbxContent' ||
        name === 'drawing' ||
        name === 'pict' ||
        name === 'del' ||
        name === 'moveFrom' ||
        name === 'sdtPr' ||
        name === 'sdtEndPr' ||
        name === 'customXmlPr' ||
        name === 'rubyPr' ||
        name === 'rt'
      ) {
        continue;
      }
      if (name === 'r') {
        const bits = ctx.styles.bits(kid(child, 'rPr'), paragraph);
        if ((bits & BIT.vanish!) !== 0) continue;
        const bold = (bits & BIT.b!) !== 0;
        const italic = (bits & BIT.i!) !== 0;
        const caps = (bits & BIT.caps!) !== 0;
        for (const rChild of kids(child)) {
          if (!isWord(rChild)) continue;
          const rName = rChild.localName!;
          if (rName === 't') {
            const text = shownText(rChild);
            if (text.length > 0) pieces.push({ text, bold, italic, caps });
          } else if (rName === 'tab' || rName === 'br' || rName === 'cr') {
            pieces.push({ text: ' ', bold, italic, caps });
          } else if (rName === 'noBreakHyphen') {
            pieces.push({ text: '-', bold, italic, caps });
          } else if ((rName === 'footnoteRef' || rName === 'endnoteRef') && noteDisplayId) {
            sawNoteRef = true;
            pieces.push({ text: `${noteDisplayId} `, bold, italic, caps });
          }
        }
        continue;
      }
      if (name === 'sdt') {
        const content = kid(child, 'sdtContent');
        if (content) walkRuns(content);
        continue;
      }
      if (name === 'ruby') {
        const base = kid(child, 'rubyBase');
        if (base) walkRuns(base);
        continue;
      }
      walkRuns(child);
    }
  };

  walkRuns(paragraph);

  const pMarkBits = ctx.styles.bits(kid(kid(paragraph, 'pPr'), 'rPr'), paragraph);
  const pMarkBold = (pMarkBits & BIT.b!) !== 0;
  const pMarkItalic = (pMarkBits & BIT.i!) !== 0;
  const pMarkCaps = (pMarkBits & BIT.caps!) !== 0;

  const numLabel = counter.label(ctx.styles.numPr(paragraph));
  if (numLabel) {
    pieces.unshift({
      text: `${numLabel} `,
      bold: pMarkBold,
      italic: pMarkItalic,
      caps: pMarkCaps,
    });
  }

  if (noteDisplayId && !sawNoteRef) {
    const rawCombined = pieces.map((p) => p.text).join('');
    const alreadyPrefixed = new RegExp(`^\\s*${escapeRegExp(noteDisplayId)}(?:\\s|\\.(?!\\d)|\\)|:|$)`).test(rawCombined);
    if (!alreadyPrefixed && rawCombined.trim().length > 0) {
      pieces.unshift({
        text: `${noteDisplayId} `,
        bold: pMarkBold,
        italic: pMarkItalic,
        caps: pMarkCaps,
      });
    }
  }

  return { tokens: tokenizePieces(pieces), sawNoteRef };
}

function extractBlocksFromContainer(
  container: El,
  ctx: ExtractionContext,
  counter: NumberCounter,
  out: IrBlock[],
  initialNoteDisplayId?: string,
): void {
  let pendingNoteId = initialNoteDisplayId;

  const extractCellTokens = (cell: El): IrToken[] => {
    const cellTokens: IrToken[] = [];
    const walkCell = (node: El): void => {
      for (const child of kids(node)) {
        if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
          const firstBranch = firstMcBranch(child);
          if (firstBranch) walkCell(firstBranch);
          continue;
        }
        if (isWord(child, 'p')) {
          const boxes: El[] = [];
          collectEmbeddedTextBoxes(child, boxes);
          for (const box of boxes) {
            const boxBlocks: IrBlock[] = [];
            extractBlocksFromContainer(box, ctx, counter, boxBlocks);
            for (const b of boxBlocks) cellTokens.push(...b.tokens);
          }
          const { tokens } = extractParagraphTokens(child, ctx, counter);
          cellTokens.push(...tokens);
        } else if (isWord(child, 'tbl')) {
          walkNestedTable(child);
        } else if (isWord(child, 'sdt')) {
          const content = kid(child, 'sdtContent');
          if (content) walkCell(content);
        } else if (isWord(child, 'customXml') || isWord(child, 'smartTag')) {
          walkCell(child);
        }
      }
    };
    const walkNestedTable = (tbl: El): void => {
      const nestedRows: IrBlock[] = [];
      extractTableRows(tbl, nestedRows);
      for (const row of nestedRows) cellTokens.push(...row.tokens);
    };
    walkCell(cell);
    return cellTokens;
  };

  const extractRowCells = (tr: El, cellsOut: IrToken[][]): void => {
    const walkTr = (node: El): void => {
      for (const child of kids(node)) {
        if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
          const firstBranch = firstMcBranch(child);
          if (firstBranch) walkTr(firstBranch);
          continue;
        }
        if (isWord(child, 'tc')) {
          cellsOut.push(extractCellTokens(child));
        } else if (isWord(child, 'sdt')) {
          const content = kid(child, 'sdtContent');
          if (content) walkTr(content);
        } else if (isWord(child, 'customXml')) {
          walkTr(child);
        }
      }
    };
    walkTr(tr);
  };

  const extractTableRows = (tbl: El, target: IrBlock[]): void => {
    const walkTbl = (node: El): void => {
      for (const child of kids(node)) {
        if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
          const firstBranch = firstMcBranch(child);
          if (firstBranch) walkTbl(firstBranch);
          continue;
        }
        if (isWord(child, 'tr')) {
          const cells: IrToken[][] = [];
          extractRowCells(child, cells);
          const rowTokens = cells.flat();
          if (cells.length > 0 && rowTokens.length > 0) {
            target.push({
              id: target.length,
              kind: 'TableRow',
              level: null,
              cells,
              tokens: rowTokens,
              page: 1,
            });
          }
        } else if (isWord(child, 'sdt')) {
          const content = kid(child, 'sdtContent');
          if (content) walkTbl(content);
        } else if (isWord(child, 'customXml')) {
          walkTbl(child);
        }
      }
    };
    walkTbl(tbl);
  };

  const walk = (node: El): void => {
    for (const child of kids(node)) {
      if (child.namespaceURI === MC && child.localName === 'AlternateContent') {
        const firstBranch = firstMcBranch(child);
        if (firstBranch) walk(firstBranch);
        continue;
      }
      if (isWord(child, 'p')) {
        const boxes: El[] = [];
        collectEmbeddedTextBoxes(child, boxes);
        for (const box of boxes) {
          extractBlocksFromContainer(box, ctx, counter, out);
        }
        const { tokens } = extractParagraphTokens(child, ctx, counter, pendingNoteId);
        if (tokens.length > 0) {
          pendingNoteId = undefined;
          const headingLevel = paragraphHeadingLevel(child, ctx.headingLevels);
          const kind: BlockKind = headingLevel !== null ? 'Heading' : 'Paragraph';
          out.push({
            id: out.length,
            kind,
            level: headingLevel,
            cells: null,
            tokens,
            page: 1,
          });
        }
      } else if (isWord(child, 'tbl')) {
        extractTableRows(child, out);
      } else if (isWord(child, 'sdt')) {
        const content = kid(child, 'sdtContent');
        if (content) walk(content);
      } else if (isWord(child, 'customXml') || isWord(child, 'smartTag')) {
        walk(child);
      }
    }
  };

  walk(container);
}

function extractNotesPart(
  notesXml: string | undefined,
  noteTagName: 'footnote' | 'endnote',
  refOrder: Map<string, string>,
  ctx: ExtractionContext,
  numberingXml: string | undefined,
  out: IrBlock[],
): void {
  if (!notesXml) return;
  const root = parse(notesXml);
  const notesCounter = new NumberCounter(numberingXml);

  for (const note of kids(root)) {
    if (!isWord(note, noteTagName)) continue;
    const noteType = note.getAttributeNS(W, 'type');
    if (noteType === 'separator' || noteType === 'continuationSeparator' || noteType === 'continuationNotice') {
      continue;
    }
    const noteId = note.getAttributeNS(W, 'id') ?? '';
    if (noteId === '-1' || noteId === '0' || (/^-?\d+$/.test(noteId) && Number(noteId) <= 0)) {
      continue;
    }
    const displayId = refOrder.get(noteId) ?? (noteId || undefined);
    extractBlocksFromContainer(note, ctx, notesCounter, out, displayId);
  }
}

export async function docxToCanonicalIr(docxBytes: Uint8Array): Promise<CanonicalDoc> {
  const files = await unzip(docxBytes);
  const documentPath = findPart(files, 'word/document.xml');
  if (!documentPath) {
    throw new Error('Invalid DOCX: missing word/document.xml');
  }

  acceptTrackedChangesInFiles(files);

  const { stylesPath, numberingPath, footnotesPath, endnotesPath } = resolveDocRelatedParts(files, documentPath);
  const documentXml = decoder.decode(files.get(documentPath)!);
  const stylesXml = stylesPath ? decoder.decode(files.get(stylesPath)!) : undefined;
  const numberingXml = numberingPath ? decoder.decode(files.get(numberingPath)!) : undefined;
  const footnotesXml = footnotesPath ? decoder.decode(files.get(footnotesPath)!) : undefined;
  const endnotesXml = endnotesPath ? decoder.decode(files.get(endnotesPath)!) : undefined;

  const docRoot = parse(documentXml);
  const body = kid(docRoot, 'body');
  if (!body) {
    throw new Error('Invalid DOCX: missing w:body in word/document.xml');
  }

  const ctx: ExtractionContext = {
    styles: new StyleSheet(stylesXml),
    headingLevels: readHeadingLevels(stylesXml),
  };
  const bodyCounter = new NumberCounter(numberingXml);

  const footnoteRefOrder = new Map<string, string>();
  const endnoteRefOrder = new Map<string, string>();
  collectNoteRefs(body, footnoteRefOrder, endnoteRefOrder);

  const bodyBlocks: IrBlock[] = [];
  extractBlocksFromContainer(body, ctx, bodyCounter, bodyBlocks);

  const footnoteBlocks: IrBlock[] = [];
  extractNotesPart(footnotesXml, 'footnote', footnoteRefOrder, ctx, numberingXml, footnoteBlocks);
  extractNotesPart(endnotesXml, 'endnote', endnoteRefOrder, ctx, numberingXml, footnoteBlocks);

  for (let i = 0; i < bodyBlocks.length; i++) bodyBlocks[i]!.id = i;
  for (let i = 0; i < footnoteBlocks.length; i++) footnoteBlocks[i]!.id = i;

  let rawTokens = 0;
  for (const b of bodyBlocks) rawTokens += b.tokens.length;
  for (const b of footnoteBlocks) rawTokens += b.tokens.length;

  return {
    source_kind: 'Docx',
    page_count: 1,
    body_blocks: bodyBlocks,
    footnote_blocks: footnoteBlocks,
    stripped_margins: 0,
    raw_tokens: rawTokens,
  };
}
