/**
 * Producer: project a `.docx` upload into the Rust core's `CanonicalDoc` IR
 * while reusing Redline's proven OOXML revision acceptance, style cascade,
 * and automatic clause numbering helpers.
 */
import { NS } from '../common/namespaces';
import { unzip, type ZipEntries } from '../common/zip';
import { acceptTrackedChangesInFiles } from './accept-changes';
import { BIT, isWord, kid, kids, NumberCounter, parse, shownText, StyleSheet } from './original-reader';
import type { BlockKind, CanonicalDoc, DocTypography, IrBlock, IrToken, TextAlign } from './pdf-protocol';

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
  fontSize?: number;
  fontFamily?: string;
}

interface CharWithMeta {
  ch: string;
  bold: boolean;
  italic: boolean;
  caps: boolean;
  fontSize: number;
  fontFamily?: string;
}

interface ParaLayout {
  align: TextAlign;
  indentLeftPt: number;
  firstLineIndentPt: number;
  spaceBeforePt: number;
  spaceAfterPt: number;
  lineHeightPt: number;
  fontSizePt?: number;
  fontFamily?: string;
}

function readNumAttr(el: El | undefined, attr: string): number | undefined {
  if (!el) return undefined;
  const raw = el.getAttributeNS(W, attr);
  if (!raw) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

function normalizeDocxAlign(jcVal: string | undefined): TextAlign {
  switch ((jcVal ?? '').toLowerCase()) {
    case 'center':
      return 'center';
    case 'right':
    case 'end':
      return 'right';
    case 'both':
    case 'distribute':
      return 'justify';
    default:
      return 'left';
  }
}

function cleanDocxFontName(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  return trimmed.length > 0 ? trimmed : undefined;
}

interface ParsedStyleNode {
  basedOn?: string;
  pPr?: El;
  rPr?: El;
}

class DocxTypographyReader {
  private readonly stylesById = new Map<string, ParsedStyleNode>();
  private defaultPPr?: El;
  private defaultRPr?: El;
  private defaultParaId?: string;
  readonly docDefaultFontFamily: string;
  readonly docDefaultFontSizePt: number;

  constructor(stylesXml: string | undefined) {
    if (stylesXml) {
      for (const node of kids(parse(stylesXml))) {
        if (node.namespaceURI === W && node.localName === 'docDefaults') {
          this.defaultPPr = kid(kid(node, 'pPrDefault'), 'pPr');
          this.defaultRPr = kid(kid(node, 'rPrDefault'), 'rPr');
          continue;
        }
        if (node.namespaceURI !== W || node.localName !== 'style') continue;
        const id = node.getAttributeNS(W, 'styleId') ?? '';
        if (!id) continue;
        const isDef = node.getAttributeNS(W, 'default');
        const stype = node.getAttributeNS(W, 'type') ?? 'paragraph';
        if (stype === 'paragraph' && isDef && !['0', 'false', 'off'].includes(isDef)) {
          this.defaultParaId = id;
        }
        this.stylesById.set(id, {
          basedOn: kid(node, 'basedOn')?.getAttributeNS(W, 'val') ?? undefined,
          pPr: kid(node, 'pPr'),
          rPr: kid(node, 'rPr'),
        });
      }
    }
    const baseStyle = this.resolveRPrChain([this.defaultRPr], this.defaultParaId);
    this.docDefaultFontFamily = baseStyle.fontFamily ?? 'Times New Roman';
    this.docDefaultFontSizePt = baseStyle.fontSize ?? DOCX_FONT_SIZE;
  }

  private lineage(id: string | undefined): ParsedStyleNode[] {
    const out: ParsedStyleNode[] = [];
    const seen = new Set<string>();
    for (let cur = id; cur && !seen.has(cur); ) {
      seen.add(cur);
      const s = this.stylesById.get(cur);
      if (!s) break;
      out.push(s);
      cur = s.basedOn;
    }
    return out;
  }

  private resolveRPrChain(
    directList: (El | undefined)[],
    paraStyleId: string | undefined,
  ): { fontSize?: number; fontFamily?: string } {
    const chain: El[] = [];
    for (const d of directList) if (d) chain.push(d);
    for (const s of this.lineage(paraStyleId)) if (s.rPr) chain.push(s.rPr);
    if (this.defaultRPr) chain.push(this.defaultRPr);

    let fontSize: number | undefined;
    let fontFamily: string | undefined;
    for (const rPr of chain) {
      if (fontSize === undefined) {
        const szHalf = readNumAttr(kid(rPr, 'sz'), 'val') ?? readNumAttr(kid(rPr, 'szCs'), 'val');
        if (szHalf && szHalf > 0) fontSize = Math.max(6, Math.min(48, szHalf / 2));
      }
      if (fontFamily === undefined) {
        const rFonts = kid(rPr, 'rFonts');
        fontFamily =
          cleanDocxFontName(rFonts?.getAttributeNS(W, 'ascii') ?? undefined) ??
          cleanDocxFontName(rFonts?.getAttributeNS(W, 'hAnsi') ?? undefined) ??
          cleanDocxFontName(rFonts?.getAttributeNS(W, 'cs') ?? undefined);
      }
      if (fontSize !== undefined && fontFamily !== undefined) break;
    }
    return { fontSize, fontFamily };
  }

  runLook(rPr: El | undefined, paragraph: El): { fontSize: number; fontFamily: string } {
    const pStyle = kid(kid(paragraph, 'pPr'), 'pStyle')?.getAttributeNS(W, 'val') ?? this.defaultParaId;
    const rStyleId = kid(rPr, 'rStyle')?.getAttributeNS(W, 'val') ?? undefined;
    const charRPrs = this.lineage(rStyleId).map((s) => s.rPr);
    const res = this.resolveRPrChain([rPr, ...charRPrs], pStyle);
    return {
      fontSize: res.fontSize ?? this.docDefaultFontSizePt,
      fontFamily: res.fontFamily ?? this.docDefaultFontFamily,
    };
  }

  paragraphLayout(paragraph: El, isHeading: boolean): ParaLayout {
    const pPr = kid(paragraph, 'pPr');
    const pStyle = kid(pPr, 'pStyle')?.getAttributeNS(W, 'val') ?? this.defaultParaId;
    const pPrChain: El[] = [];
    if (pPr) pPrChain.push(pPr);
    for (const s of this.lineage(pStyle)) if (s.pPr) pPrChain.push(s.pPr);
    if (this.defaultPPr) pPrChain.push(this.defaultPPr);

    let jc: string | undefined;
    let indentLeftTw: number | undefined;
    let firstLineTw: number | undefined;
    let hangingTw: number | undefined;
    let spaceBeforeTw: number | undefined;
    let spaceAfterTw: number | undefined;
    let lineVal: number | undefined;
    let lineRule: string | undefined;

    for (const pr of pPrChain) {
      if (jc === undefined) jc = kid(pr, 'jc')?.getAttributeNS(W, 'val') ?? undefined;
      const ind = kid(pr, 'ind');
      if (ind) {
        if (indentLeftTw === undefined) indentLeftTw = readNumAttr(ind, 'left') ?? readNumAttr(ind, 'start');
        if (firstLineTw === undefined && hangingTw === undefined) {
          hangingTw = readNumAttr(ind, 'hanging');
          firstLineTw = readNumAttr(ind, 'firstLine');
        }
      }
      const sp = kid(pr, 'spacing');
      if (sp) {
        if (spaceBeforeTw === undefined) spaceBeforeTw = readNumAttr(sp, 'before');
        if (spaceAfterTw === undefined) spaceAfterTw = readNumAttr(sp, 'after');
        if (lineVal === undefined) {
          lineVal = readNumAttr(sp, 'line');
          lineRule = sp.getAttributeNS(W, 'lineRule') ?? undefined;
        }
      }
    }

    const rRes = this.resolveRPrChain([kid(pPr, 'rPr')], pStyle);
    const fs = rRes.fontSize ?? this.docDefaultFontSizePt;
    const lineHeightPt =
      lineVal && lineVal > 0
        ? lineRule === 'exact' || lineRule === 'atLeast'
          ? Math.max(fs * 1.12, Math.min(fs * 2.0, lineVal / 20))
          : Math.max(fs * 1.12, Math.min(fs * 2.0, fs * (lineVal / 240) * 1.15))
        : Math.max(fs * 1.15, Math.min(fs * 1.8, fs * 1.25));

    const indentLeftPt = Math.max(0, Math.min(360, (indentLeftTw ?? 0) / 20));
    const firstLineIndentPt = hangingTw
      ? -Math.min(72, hangingTw / 20)
      : firstLineTw
        ? Math.min(72, firstLineTw / 20)
        : 0;

    return {
      align: normalizeDocxAlign(jc),
      indentLeftPt,
      firstLineIndentPt,
      spaceBeforePt: Math.max(0, Math.min(36, (spaceBeforeTw ?? (isHeading ? 120 : 0)) / 20)),
      spaceAfterPt: Math.max(0, Math.min(36, (spaceAfterTw ?? 120) / 20)),
      lineHeightPt,
      fontSizePt: fs,
      fontFamily: rRes.fontFamily ?? this.docDefaultFontFamily,
    };
  }
}

function readSectionTypography(body: El, typoReader: DocxTypographyReader): DocTypography {
  const bodyKids = kids(body);
  let sectPr: El | undefined;
  for (let i = bodyKids.length - 1; i >= 0; i--) {
    const k = bodyKids[i]!;
    if (isWord(k, 'sectPr')) {
      sectPr = k;
      break;
    }
    if (isWord(k, 'p')) {
      const pSect = kid(kid(k, 'pPr'), 'sectPr');
      if (pSect) {
        sectPr = pSect;
        break;
      }
    }
  }
  const pgSz = kid(sectPr, 'pgSz');
  const pgMar = kid(sectPr, 'pgMar');
  const wTw = readNumAttr(pgSz, 'w') ?? 12240;
  const hTw = readNumAttr(pgSz, 'h') ?? 15840;
  const mLeftTw = readNumAttr(pgMar, 'left') ?? 1440;
  const mRightTw = readNumAttr(pgMar, 'right') ?? 1440;
  const mTopTw = readNumAttr(pgMar, 'top') ?? 1440;
  const mBottomTw = readNumAttr(pgMar, 'bottom') ?? 1440;
  const fs = typoReader.docDefaultFontSizePt;

  return {
    page_width_pt: Math.max(200, Math.min(1800, wTw / 20)),
    page_height_pt: Math.max(200, Math.min(2400, hTw / 20)),
    margin_left_pt: Math.max(24, Math.min(180, mLeftTw / 20)),
    margin_right_pt: Math.max(24, Math.min(180, mRightTw / 20)),
    margin_top_pt: Math.max(24, Math.min(180, mTopTw / 20)),
    margin_bottom_pt: Math.max(24, Math.min(180, mBottomTw / 20)),
    body_font_family: typoReader.docDefaultFontFamily,
    body_font_size_pt: fs,
    body_line_height_pt: Math.max(fs * 1.15, fs * 1.25),
  };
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
 * while preserving each codepoint's resolved `bold`, `italic`, `caps`, `fontSize`, and `fontFamily`.
 */
function tokenizePieces(pieces: TextPiece[]): IrToken[] {
  const rawChars: CharWithMeta[] = [];
  for (const piece of pieces) {
    const fs = piece.fontSize ?? DOCX_FONT_SIZE;
    const pushCh = (ch: string): void => {
      rawChars.push({
        ch,
        bold: piece.bold,
        italic: piece.italic,
        caps: piece.caps,
        fontSize: fs,
        fontFamily: piece.fontFamily,
      });
    };
    for (const ch of piece.text) {
      if (DROPPED_CHARS.has(ch)) continue;
      if (SPACE_CHARS.has(ch)) pushCh(' ');
      else if (SINGLE_QUOTE_CHARS.has(ch)) pushCh('\'');
      else if (DOUBLE_QUOTE_CHARS.has(ch)) pushCh('"');
      else if (DASH_CHARS.has(ch)) pushCh('-');
      else if (ch in LIGATURES) {
        for (const expanded of LIGATURES[ch]!) pushCh(expanded);
      } else {
        pushCh(ch);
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
    const first = slice[0]!;
    tokens.push({
      raw,
      norm: raw.toLowerCase(),
      page: 1,
      x: 0,
      y: 0,
      w: 0,
      h: 0,
      font_size: first.fontSize,
      bold,
      italic,
      caps: hasCapsStyle || isAllCapsWord(raw),
      source: 'Docx',
      confidence: 1,
      font_family: first.fontFamily ?? null,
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
  typo: DocxTypographyReader;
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
        const rPr = kid(child, 'rPr');
        const bits = ctx.styles.bits(rPr, paragraph);
        if ((bits & BIT.vanish!) !== 0) continue;
        const bold = (bits & BIT.b!) !== 0;
        const italic = (bits & BIT.i!) !== 0;
        const caps = (bits & BIT.caps!) !== 0;
        const look = ctx.typo.runLook(rPr, paragraph);
        for (const rChild of kids(child)) {
          if (!isWord(rChild)) continue;
          const rName = rChild.localName!;
          if (rName === 't') {
            const text = shownText(rChild);
            if (text.length > 0) {
              pieces.push({
                text,
                bold,
                italic,
                caps,
                fontSize: look.fontSize,
                fontFamily: look.fontFamily,
              });
            }
          } else if (rName === 'tab' || rName === 'br' || rName === 'cr') {
            pieces.push({ text: ' ', bold, italic, caps, fontSize: look.fontSize, fontFamily: look.fontFamily });
          } else if (rName === 'noBreakHyphen') {
            pieces.push({ text: '-', bold, italic, caps, fontSize: look.fontSize, fontFamily: look.fontFamily });
          } else if ((rName === 'footnoteRef' || rName === 'endnoteRef') && noteDisplayId) {
            sawNoteRef = true;
            pieces.push({
              text: `${noteDisplayId} `,
              bold,
              italic,
              caps,
              fontSize: look.fontSize,
              fontFamily: look.fontFamily,
            });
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

  const pMarkRPr = kid(kid(paragraph, 'pPr'), 'rPr');
  const pMarkBits = ctx.styles.bits(pMarkRPr, paragraph);
  const pMarkBold = (pMarkBits & BIT.b!) !== 0;
  const pMarkItalic = (pMarkBits & BIT.i!) !== 0;
  const pMarkCaps = (pMarkBits & BIT.caps!) !== 0;
  const pMarkLook = ctx.typo.runLook(pMarkRPr, paragraph);

  const numLabel = counter.label(ctx.styles.numPr(paragraph));
  if (numLabel) {
    pieces.unshift({
      text: `${numLabel} `,
      bold: pMarkBold,
      italic: pMarkItalic,
      caps: pMarkCaps,
      fontSize: pMarkLook.fontSize,
      fontFamily: pMarkLook.fontFamily,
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
        fontSize: pMarkLook.fontSize,
        fontFamily: pMarkLook.fontFamily,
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
              align: 'left',
              indent_left_pt: 0,
              first_line_indent_pt: 0,
              space_before_pt: 0,
              space_after_pt: 4,
              line_height_pt: Math.max(12, ctx.typo.docDefaultFontSizePt * 1.25),
              font_size_pt: ctx.typo.docDefaultFontSizePt,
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
          const layout = ctx.typo.paragraphLayout(child, kind === 'Heading');
          const tokenSizes = tokens
            .map((t) => t.font_size)
            .filter((s): s is number => typeof s === 'number' && Number.isFinite(s) && s > 0)
            .sort((a, b) => a - b);
          const effFontSize =
            tokenSizes.length > 0
              ? tokenSizes[Math.floor(tokenSizes.length / 2)]!
              : layout.fontSizePt ?? null;
          const effLineHeight =
            effFontSize !== null
              ? Math.max(layout.lineHeightPt, effFontSize * 1.15)
              : layout.lineHeightPt;
          out.push({
            id: out.length,
            kind,
            level: headingLevel,
            cells: null,
            tokens,
            page: 1,
            align: layout.align,
            indent_left_pt: layout.indentLeftPt,
            first_line_indent_pt: layout.firstLineIndentPt,
            space_before_pt: layout.spaceBeforePt,
            space_after_pt: layout.spaceAfterPt,
            line_height_pt: effLineHeight,
            font_size_pt: effFontSize,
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

  const typo = new DocxTypographyReader(stylesXml);
  const ctx: ExtractionContext = {
    styles: new StyleSheet(stylesXml),
    headingLevels: readHeadingLevels(stylesXml),
    typo,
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
    typography: readSectionTypography(body, typo),
  };
}
