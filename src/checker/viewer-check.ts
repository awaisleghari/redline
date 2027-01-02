/**
 * Independent check comparing a static redline Word file against the laid-out
 * pages shown in the in-browser viewer.
 *
 * Reads the `.docx` from its raw bytes using the Checker's own parser and
 * compares visible words, figures, order, and automatic clause numbers against
 * the viewer DOM snapshot. Ignores page-number fields (`PAGE`, `NUMPAGES`,
 * `SECTIONPAGES`) and layout repeats (running headers/footers, repeated table
 * header rows).
 *
 * Imports ONLY from `src/checker/` and `src/common/namespaces`.
 */
import { NS } from '../common/namespaces';
import { FORMAT } from './formatting';
import { DocxPackage, PackageError } from './package';
import { CHECK_TITLES, type CheckFailure, type CheckReport, type CheckResult } from './report';
import { CHAR, MARK, readStories, type Para } from './stories';
import { attribute, child, is, type XmlElement } from './xml';

export type ViewerBlockKind = 'body' | 'textbox' | 'footnote' | 'endnote' | 'header' | 'footer';

export interface ViewerBlockSnapshot {
  kind: ViewerBlockKind;
  text: string;
  listMarker?: string;
  symbolCount?: number;
  symbols?: string[];
  noteNumber?: string;
  noteId?: string;
  customMark?: boolean;
  sourceAnchor?: string;
  fragmentIndex?: number;
  boxId?: string;
}

export interface ViewerOffPageText {
  text: string;
  side: 'top' | 'bottom' | 'left' | 'right';
}

export interface ViewerPageSnapshot {
  page: number;
  blocks: ViewerBlockSnapshot[];
  sectionIndex?: number;
  pageInSection?: number;
  displayedPageNumber?: string;
  isSectionFiller?: boolean;
  underlinedTabs?: number;
  offPageTexts?: ViewerOffPageText[];
}

export interface ViewerCheckInput {
  /** The static redline Word file that passed the Checker. */
  staticRedline: Uint8Array;
  /** Ordered snapshot of the laid-out `.page-box` elements shown on screen. */
  pages: ViewerPageSnapshot[];
}

const W = NS.w;
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';

function normalizeText(raw: string): string {
  return raw
    .normalize('NFKC')
    .toLowerCase()
    .replace(/ß/g, 'ss')
    .replace(/[\u2010\u2011\u2212]/g, '-')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u00a0/g, ' ')
    .replace(/\u00ad/g, '');
}

const TOKEN_RE = /[\p{L}\p{N}]+(?:[.,'/][\p{L}\p{N}]+)*|[$£€%¶-]/gu;

function tokenize(raw: string): string[] {
  const norm = normalizeText(raw);
  const out: string[] = [];
  for (const m of norm.matchAll(TOKEN_RE)) out.push(m[0]);
  return out;
}

function isPageNumberFieldInstr(instr: string): boolean {
  const kw = instr.trim().split(/\s+/)[0]?.toUpperCase() ?? '';
  return kw === 'PAGE' || kw === 'NUMPAGES' || kw === 'SECTIONPAGES';
}

const SPACE_MARKERS = ['⟦alignment tab⟧', MARK.pageBreak, MARK.columnBreak];

/** Independent OOXML w:sym glyph mapping for Wingdings, Wingdings 2, Wingdings 3, Symbol, and Webdings. */
function mapExpectedSymbol(font: string, charHex: string): string {
  const raw = Number.parseInt(charHex.trim(), 16);
  if (!Number.isFinite(raw)) return '□';
  const low = raw & 0xff;
  const fl = font.trim().toLowerCase();
  if (fl === 'wingdings 2') {
    const tbl: Record<number, string> = {
      0x4f: '✗', 0x50: '✓', 0x51: '☒', 0x52: '☑', 0x53: '☒', 0x54: '☒', 0x55: '✗', 0x56: '✗', 0x57: '✗',
      0x97: '●', 0x98: '○', 0xa0: '▪', 0xa2: '•', 0xa3: '☐', 0xa4: '■', 0xa5: '▪', 0xa6: '▪', 0xa7: '▪', 0xa8: '□',
    };
    return tbl[low] ?? (raw >= 0x20 && raw <= 0x7e ? String.fromCharCode(raw) : '□');
  }
  if (fl === 'wingdings 3') {
    const tbl: Record<number, string> = {
      0x66: '←', 0x67: '→', 0x68: '↑', 0x69: '↓',
      0x6f: '←', 0x70: '→', 0x71: '↑', 0x72: '↓',
      0x7b: '▴', 0x7c: '◂', 0x7d: '▸', 0x7e: '▾',
      0x7f: '←', 0x80: '→', 0x81: '↑', 0x82: '↓', 0x83: '▸',
      0xac: '←', 0xad: '↑', 0xae: '→', 0xaf: '↓',
    };
    return tbl[low] ?? (raw >= 0x20 && raw <= 0x7e ? String.fromCharCode(raw) : '□');
  }
  if (fl === 'wingdings') {
    const tbl: Record<number, string> = {
      0x28: '☎', 0x29: '✆', 0x2a: '✉', 0x2b: '✉',
      0x4a: '☺', 0x4b: '😐', 0x4c: '☹',
      0x6c: '●', 0x6d: '❍', 0x6e: '■',
      0x6f: '☐', 0x70: '☐', 0x71: '☐', 0x72: '☐',
      0x73: '◆', 0x74: '◆', 0x75: '◆', 0x76: '❖', 0x77: '◆',
      0x78: '☒', 0x96: '–', 0x97: '—', 0x9f: '•',
      0xa0: '▪', 0xa1: '○', 0xa2: '●', 0xa7: '▪', 0xa8: '☐', 0xab: '★',
      0xac: '←', 0xad: '↑', 0xae: '→', 0xaf: '↓',
      0xd7: '←', 0xd8: '→', 0xd9: '↑', 0xda: '↓',
      0xdf: '←', 0xe0: '→', 0xe1: '↑', 0xe2: '↓',
      0xe7: '←', 0xe8: '→', 0xe9: '↑', 0xea: '↓',
      0xef: '←', 0xf0: '→', 0xf1: '↑', 0xf2: '↓',
      0xf3: '↔', 0xf4: '↕',
      0xfb: '✗', 0xfc: '✓', 0xfd: '☒', 0xfe: '☑',
    };
    return tbl[low] ?? '□';
  }
  if (fl === 'symbol') {
    if (low >= 0x30 && low <= 0x39) return String.fromCharCode(low);
    const tbl: Record<number, string> = {
      0x22: '∀', 0x24: '∃', 0x27: '∋', 0x28: '(', 0x29: ')', 0x2a: '∗', 0x2b: '+', 0x2c: ',', 0x2d: '−', 0x2e: '.', 0x2f: '/',
      0x3a: ':', 0x3b: ';', 0x3c: '<', 0x3d: '=', 0x3e: '>', 0x3f: '?',
      0x40: '≅', 0x41: 'Α', 0x42: 'Β', 0x43: 'Χ', 0x44: 'Δ', 0x45: 'Ε', 0x46: 'Φ', 0x47: 'Γ',
      0x48: 'Η', 0x49: 'Ι', 0x4a: 'ϑ', 0x4b: 'Κ', 0x4c: 'Λ', 0x4d: 'Μ', 0x4e: 'Ν', 0x4f: 'Ο',
      0x50: 'Π', 0x51: 'Θ', 0x52: 'Ρ', 0x53: 'Σ', 0x54: 'Τ', 0x55: 'Υ', 0x56: 'ς', 0x57: 'Ω',
      0x58: 'Ξ', 0x59: 'Ψ', 0x5a: 'Ζ', 0x5b: '[', 0x5c: '∴', 0x5d: ']', 0x5e: '⊥', 0x5f: '_',
      0x61: 'α', 0x62: 'β', 0x63: 'χ', 0x64: 'δ', 0x65: 'ε', 0x66: 'φ', 0x67: 'γ', 0x68: 'η',
      0x69: 'ι', 0x6a: 'ϕ', 0x6b: 'κ', 0x6c: 'λ', 0x6d: 'μ', 0x6e: 'ν', 0x6f: 'ο', 0x70: 'π',
      0x71: 'θ', 0x72: 'ρ', 0x73: 'σ', 0x74: 'τ', 0x75: 'υ', 0x76: 'ϖ', 0x77: 'ω', 0x78: 'ξ',
      0x79: 'ψ', 0x7a: 'ζ', 0x7b: '{', 0x7c: '|', 0x7d: '}', 0x7e: '∼',
      0xa1: 'ϒ', 0xa2: '′', 0xa3: '≤', 0xa4: '⁄', 0xa5: '∞', 0xa6: 'ƒ', 0xa7: '♣', 0xa8: '♦', 0xa9: '♥', 0xaa: '♠',
      0xab: '↔', 0xac: '←', 0xad: '↑', 0xae: '→', 0xaf: '↓', 0xb0: '°', 0xb1: '±', 0xb2: '″',
      0xb3: '≥', 0xb4: '×', 0xb5: '∝', 0xb6: '∂', 0xb7: '•', 0xb8: '÷', 0xb9: '≠', 0xba: '≡',
      0xbb: '≈', 0xbc: '…', 0xbd: '⏐', 0xbe: '⎯', 0xbf: '↵', 0xc0: 'ℵ', 0xc1: 'ℑ', 0xc2: 'ℜ', 0xc3: '℘', 0xc4: '⊗', 0xc5: '⊕', 0xc6: '∅', 0xc7: '∩',
      0xc8: '∪', 0xc9: '⊃', 0xca: '⊇', 0xcb: '⊄', 0xcc: '⊂', 0xcd: '⊆', 0xce: '∈', 0xcf: '∉',
      0xd0: '∠', 0xd1: '∇', 0xd2: '®', 0xd3: '©', 0xd4: '™', 0xd5: '∏', 0xd6: '√', 0xd7: '⋅',
      0xd8: '¬', 0xd9: '∧', 0xda: '∨', 0xdb: '⇔', 0xdc: '⇐', 0xdd: '⇑', 0xde: '⇒', 0xdf: '⇓',
      0xe0: '◊', 0xe1: '⟨', 0xe2: '®', 0xe3: '©', 0xe4: '™', 0xe5: '∑',
      0xe6: '⎛', 0xe7: '⎜', 0xe8: '⎝', 0xe9: '⎡', 0xea: '⎢', 0xeb: '⎣', 0xec: '⎧', 0xed: '⎨', 0xee: '⎩', 0xef: '⎪',
      0xf1: '⟩', 0xf2: '∫', 0xf3: '⌠', 0xf4: '⎮', 0xf5: '⌡', 0xf6: '⎞', 0xf7: '⎟', 0xf8: '⎠', 0xf9: '⎤', 0xfa: '⎥', 0xfb: '⎦', 0xfc: '⎫', 0xfd: '⎬', 0xfe: '⎭',
    };
    return tbl[low] ?? '□';
  }
  if (fl === 'webdings') {
    const tbl: Record<number, string> = {
      0x33: '◀', 0x34: '▶', 0x35: '▲', 0x36: '▼', 0x37: '⏪', 0x38: '⏩', 0x3d: '●',
      0x61: '✓', 0x63: '☐', 0x67: '■', 0x6e: '●', 0x72: '✗',
    };
    return tbl[low] ?? '□';
  }
  if (raw >= 0x20 && raw <= 0xd7ff && !(raw >= 0xf000 && raw <= 0xf0ff)) return String.fromCodePoint(raw);
  return '□';
}

function visibleParaText(para: Para): { text: string; symbols: string[]; underlinedTabs: number } {
  const txt = para.text;
  // Pre-scan field markers to identify interleaved frames (begin1, begin2, sep1, res1, sep2, res2, end1, end2)
  // vs strictly nested fields (IF containing MERGEFIELD).
  const interleavedBegins = new Set<number>();
  {
    const scanStack: { beginIdx: number; hasSep: boolean }[] = [];
    let fIdx = 0;
    for (let i = 0; i < txt.length; ) {
      if (txt.startsWith(MARK.fieldBegin, i)) {
        scanStack.push({ beginIdx: fIdx++, hasSep: false });
        i += MARK.fieldBegin.length;
        continue;
      }
      if (txt.startsWith(MARK.fieldResult, i)) {
        const top = scanStack[scanStack.length - 1];
        for (let j = scanStack.length - 1; j >= 0; j--) {
          if (!scanStack[j]!.hasSep) {
            scanStack[j]!.hasSep = true;
            if (top && top !== scanStack[j] && top.hasSep) {
              interleavedBegins.add(scanStack[j]!.beginIdx);
            }
            break;
          }
        }
        i += MARK.fieldResult.length;
        continue;
      }
      if (txt.startsWith(MARK.fieldEnd, i)) {
        scanStack.pop();
        i += MARK.fieldEnd.length;
        continue;
      }
      i++;
    }
  }

  let out = '';
  let underlinedTabs = 0;
  const symbols: string[] = [];
  const fieldStack: {
    inResult: boolean;
    interleaved: boolean;
    instr: string;
    skipResult: boolean;
    hidden: boolean;
    hasResultText: boolean;
    def: NonNullable<Para['fieldDefs']>[number] | undefined;
  }[] = [];
  let fieldIdx = 0;

  for (let i = 0; i < txt.length; ) {
    if (txt.startsWith(MARK.fieldBegin, i)) {
      const code = para.meta.charCodeAt(i);
      const hidden = (code & FORMAT.hidden) !== 0;
      const idx = fieldIdx++;
      fieldStack.push({
        inResult: false,
        interleaved: interleavedBegins.has(idx),
        instr: '',
        skipResult: false,
        hidden,
        hasResultText: false,
        def: para.fieldDefs?.[idx] ?? undefined,
      });
      i += MARK.fieldBegin.length;
      continue;
    }
    if (txt.startsWith(MARK.fieldResult, i)) {
      for (let j = fieldStack.length - 1; j >= 0; j--) {
        const frame = fieldStack[j]!;
        if (!frame.inResult) {
          frame.inResult = true;
          frame.skipResult = isPageNumberFieldInstr(frame.instr);
          break;
        }
      }
      i += MARK.fieldResult.length;
      continue;
    }
    if (txt.startsWith(MARK.fieldEnd, i)) {
      const frame = fieldStack.pop();
      const outerSkipped = fieldStack.some((f) => (!f.inResult && !f.interleaved) || f.skipResult);
      if (frame && !frame.hidden && !outerSkipped && frame.def) {
        if (frame.def.kind === 'checkbox') {
          symbols.push(frame.def.checked ? '☑' : '☐');
          out += ' ';
        } else if (frame.def.kind === 'dropdown' && frame.def.value && !frame.hasResultText) {
          out += frame.def.value;
        }
      }
      i += MARK.fieldEnd.length;
      continue;
    }
    const spaceMarker = SPACE_MARKERS.find((m) => txt.startsWith(m, i));
    if (spaceMarker) {
      if (!fieldStack.some((f) => (!f.inResult && !f.interleaved) || f.skipResult)) {
        out += ' ';
        if (spaceMarker === '⟦alignment tab⟧') {
          const tCode = para.meta.charCodeAt(i);
          if ((tCode & FORMAT.hidden) === 0 && (tCode & FORMAT.underline) !== 0) underlinedTabs += 1;
        }
      }
      i += spaceMarker.length;
      continue;
    }
    const code = para.meta.charCodeAt(i);
    const ch = txt[i]!;
    if ((code & FORMAT.hidden) !== 0) {
      i++;
      continue;
    }
    const top = fieldStack[fieldStack.length - 1];
    if (top && !top.inResult) {
      top.instr += ch;
      i++;
      continue;
    }
    if (fieldStack.some((f) => (!f.inResult && !f.interleaved) || f.skipResult)) {
      i++;
      continue;
    }
    if ((code & CHAR.isText) !== 0) {
      out += ch;
      if (ch.trim() && top) top.hasResultText = true;
    } else if (ch === '\t' || ch === '\n' || ch === ' ') {
      if (ch === '\t' && (code & FORMAT.underline) !== 0) underlinedTabs += 1;
      out += ' ';
    } else if (ch === '\u2011') {
      out += '-';
    } else if (ch === '⟦') {
      const end = txt.indexOf('⟧', i);
      const token = end >= 0 ? txt.slice(i, end + 1) : '';
      if (token.startsWith('⟦symbol ')) {
        const inner = token.slice('⟦symbol '.length, -1).trim();
        const lastSp = inner.lastIndexOf(' ');
        const font = lastSp >= 0 ? inner.slice(0, lastSp) : '';
        const hex = lastSp >= 0 ? inner.slice(lastSp + 1) : inner;
        const sym = mapExpectedSymbol(font, hex);
        symbols.push(sym);
        out += /[\p{L}\p{N}]/u.test(sym) ? sym : ' ';
      }
      i = end >= 0 ? end + 1 : i + 1;
      continue;
    }
    i++;
  }
  return { text: out, symbols, underlinedTabs };
}

interface NotePrSpec {
  numFmt?: string;
  numStart?: number;
  numRestart?: string;
}

function readNotePr(parent: XmlElement, tag: 'footnotePr' | 'endnotePr'): NotePrSpec {
  const el = child(parent, W, tag);
  if (!el) return {};
  const fmtEl = child(el, W, 'numFmt');
  const startEl = child(el, W, 'numStart');
  const restartEl = child(el, W, 'numRestart');
  const startRaw = startEl ? Number(attribute(startEl, W, 'val')) : Number.NaN;
  return {
    numFmt: fmtEl ? attribute(fmtEl, W, 'val') : undefined,
    numStart: Number.isFinite(startRaw) && startRaw >= 1 ? startRaw : undefined,
    numRestart: restartEl ? attribute(restartEl, W, 'val') : undefined,
  };
}

function formatNoteNum(n: number, fmt: string): string {
  if (fmt === 'decimal') return String(n);
  if (fmt === 'decimalZero') return n < 10 ? `0${n}` : String(n);
  if (fmt === 'chicago') {
    const syms = ['*', '†', '‡', '§'];
    if (n < 1) return '';
    return syms[(n - 1) % 4]!.repeat(Math.floor((n - 1) / 4) + 1);
  }
  if (fmt === 'lowerLetter' || fmt === 'upperLetter') {
    if (n < 1) return '';
    const ch = String.fromCharCode((fmt === 'upperLetter' ? 65 : 97) + ((n - 1) % 26));
    return ch.repeat(Math.floor((n - 1) / 26) + 1);
  }
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    if (n < 1 || n > 3999) return '';
    const table: [number, string][] = [
      [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
      [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
    ];
    let rem = n;
    let out = '';
    for (const [size, sym] of table) {
      while (rem >= size) {
        out += sym;
        rem -= size;
      }
    }
    return fmt === 'upperRoman' ? out.toUpperCase() : out;
  }
  return String(n);
}

function readSettingsNotePr(pkg: DocxPackage, main: string): { fn: NotePrSpec; en: NotePrSpec } {
  const settingsPart = pkg.relationshipsOfType(main, 'settings')[0]?.partName;
  if (!settingsPart || !pkg.has(settingsPart)) return { fn: {}, en: {} };
  const root = pkg.xml(settingsPart);
  return { fn: readNotePr(root, 'footnotePr'), en: readNotePr(root, 'endnotePr') };
}

function isBulletMarker(marker: string): boolean {
  const trimmed = marker.replace(/\s+/g, '');
  if (!trimmed || trimmed === 'o') return true;
  // Common bullet glyphs / private-use Symbol bullets carry no alphanumeric clause number.
  return !/[\p{L}\p{N}]/u.test(trimmed);
}

function normalizeMarker(marker: string): string {
  return normalizeText(marker).replace(/\s+/g, '').trim();
}

const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const V_NS = 'urn:schemas-microsoft-com:vml';

function readEvenAndOddHeaders(pkg: DocxPackage, main: string): boolean {
  const settingsPart = pkg.relationshipsOfType(main, 'settings')[0]?.partName;
  if (!settingsPart || !pkg.has(settingsPart)) return false;
  const root = pkg.xml(settingsPart);
  const el = child(root, W, 'evenAndOddHeaders');
  if (!el) return false;
  const val = attribute(el, W, 'val') ?? '1';
  return val !== '0' && val !== 'false' && val !== 'off';
}

function isRunHidden(rEl: XmlElement): boolean {
  const rPr = child(rEl, W, 'rPr');
  if (!rPr) return false;
  const vanish = child(rPr, W, 'vanish');
  if (!vanish) return false;
  const val = attribute(vanish, W, 'val') ?? '1';
  return val !== '0' && val !== 'false' && val !== 'off';
}

/** Extract visible text from a header/footer XML part, omitting PAGE/NUMPAGES/SECTIONPAGES cached results and off-paper anchors. */
function hfVisibleTextWithoutPageFields(root: XmlElement, pageWidthPt?: number, marginLeftPt = 72, marginRightPt = 72): string {
  const out: string[] = [];
  const stack: { inResult: boolean; instr: string; skipResult: boolean }[] = [];
  const isPageField = (instr: string): boolean => {
    const kw = instr.trim().split(/\s+/)[0]?.toUpperCase() ?? '';
    return kw === 'PAGE' || kw === 'NUMPAGES' || kw === 'SECTIONPAGES';
  };
  const isOffPaperAnchor = (el: XmlElement): boolean => {
    if (pageWidthPt === undefined) return false;
    if (!el.ns.includes('wordprocessingDrawing') || el.name !== 'anchor') return false;
    const posH = el.children.find((c) => c.ns.includes('wordprocessingDrawing') && c.name === 'positionH');
    if (!posH) return false;
    const align = posH.children.find((c) => c.ns.includes('wordprocessingDrawing') && c.name === 'align');
    if (align) return false;
    const offEl = posH.children.find((c) => c.ns.includes('wordprocessingDrawing') && c.name === 'posOffset');
    if (!offEl) return false;
    const emu = Number(offEl.text.trim());
    if (!Number.isFinite(emu)) return false;
    const offPt = emu / 12700;
    const rel = [...posH.attributes].find(([k]) => k === 'relativeFrom' || k.endsWith('|relativeFrom'))?.[1] ?? 'column';
    const effX =
      rel === 'page'
        ? offPt
        : rel === 'rightMargin'
          ? pageWidthPt - marginRightPt + offPt
          : marginLeftPt + offPt;
    if (effX >= pageWidthPt) return true;
    const ext = el.children.find((c) => c.ns.includes('wordprocessingDrawing') && c.name === 'extent');
    const cxRaw = ext ? [...ext.attributes].find(([k]) => k === 'cx' || k.endsWith('|cx'))?.[1] : undefined;
    const cx = cxRaw !== undefined ? Number(cxRaw) : NaN;
    if (Number.isFinite(cx) && cx > 0 && effX + cx / 12700 <= 0) return true;
    return false;
  };
  const walk = (el: XmlElement): void => {
    if (el.ns === W && ['rPr', 'pPr', 'tblPr', 'trPr', 'tcPr', 'bookmarkStart', 'bookmarkEnd'].includes(el.name)) return;
    if (el.ns === V_NS && el.name === 'shapetype') return;
    if (isOffPaperAnchor(el)) return;
    if (el.ns === MC_NS && el.name === 'AlternateContent') {
      const choice = el.children.find((c) => c.ns === MC_NS && c.name === 'Choice');
      const fallback = el.children.find((c) => c.ns === MC_NS && c.name === 'Fallback');
      const pick = choice ?? fallback;
      if (pick) for (const c of pick.children) walk(c);
      return;
    }
    if (el.ns === W && el.name === 'r' && isRunHidden(el)) return;
    if (el.ns === W && el.name === 'fldSimple') {
      if (isPageField(attribute(el, W, 'instr') ?? '')) return;
      for (const c of el.children) walk(c);
      return;
    }
    if (el.ns === W && el.name === 'pgNum') return;
    if (el.ns === W && el.name === 'fldChar') {
      const ty = attribute(el, W, 'fldCharType') ?? '';
      if (ty === 'begin') stack.push({ inResult: false, instr: '', skipResult: false });
      else if (ty === 'separate') {
        for (let j = stack.length - 1; j >= 0; j--) {
          if (!stack[j]!.inResult) {
            stack[j]!.inResult = true;
            stack[j]!.skipResult = isPageField(stack[j]!.instr);
            break;
          }
        }
      } else if (ty === 'end') {
        stack.pop();
      }
      return;
    }
    if (el.ns === W && el.name === 'instrText') {
      const top = stack[stack.length - 1];
      if (top && !top.inResult) top.instr += el.text;
      return;
    }
    if (el.ns === W && (el.name === 't' || el.name === 'delText')) {
      const skipping = stack.some((f) => !f.inResult || f.skipResult);
      if (!skipping && el.text) out.push(el.text);
      return;
    }
    if (el.ns === W && el.name === 'noBreakHyphen') {
      if (!stack.some((f) => !f.inResult || f.skipResult)) out.push('-');
      return;
    }
    if (el.ns === W && (el.name === 'tab' || el.name === 'br' || el.name === 'cr' || el.name === 'p' || el.name === 'tc' || el.name === 'txbxContent')) {
      out.push(' ');
    }
    for (const c of el.children) walk(c);
    if (el.ns === W && (el.name === 'p' || el.name === 'tc' || el.name === 'txbxContent')) {
      out.push(' ');
    }
  };
  walk(root);
  return out.join('');
}

const NUM_SENTINEL_PREFIX = '§NUM:';

function formatTokenForReport(tok: string): string {
  return tok.startsWith(NUM_SENTINEL_PREFIX) ? `[#${tok.slice(NUM_SENTINEL_PREFIX.length)}]` : tok;
}

interface SplitRejoin {
  consume: number;
  joined: string[];
}

interface MergedBlock extends ViewerBlockSnapshot {
  /** Token indices inside `tokenize(text)` where an unhyphenated no-space fragment boundary occurred. */
  splitBoundaries?: { tokIdx: number; joined: string[] }[];
}

function firstSequenceMismatch(
  expected: string[],
  found: string[],
  label: string,
  splitRejoins?: Map<number, SplitRejoin>,
): CheckFailure | undefined {
  let ei = 0;
  let fi = 0;
  while (ei < expected.length || fi < found.length) {
    const exp = expected[ei];
    const fnd = found[fi];
    if (exp === fnd) {
      ei += 1;
      fi += 1;
      continue;
    }
    const rejoin = splitRejoins?.get(fi);
    if (rejoin && rejoin.joined.length > 0 && fi + rejoin.consume <= found.length && ei + rejoin.joined.length <= expected.length) {
      let ok = true;
      for (let k = 0; k < rejoin.joined.length; k++) {
        if (expected[ei + k] !== rejoin.joined[k]) {
          ok = false;
          break;
        }
      }
      if (ok) {
        ei += rejoin.joined.length;
        fi += rejoin.consume;
        continue;
      }
    }
    const isNumMismatch =
      (exp?.startsWith(NUM_SENTINEL_PREFIX) ?? false) ||
      (fnd?.startsWith(NUM_SENTINEL_PREFIX) ?? false);
    const effectiveLabel = isNumMismatch ? 'clause numbers' : label;
    const expFrom = Math.max(0, ei - 3);
    const fndFrom = Math.max(0, fi - 3);
    const expSlice = expected.slice(expFrom, ei + 6).map(formatTokenForReport).join(' ');
    const fndSlice = found.slice(fndFrom, fi + 6).map(formatTokenForReport).join(' ');
    return {
      message: `The ${effectiveLabel} on screen does not match the Word file.`,
      where: `${effectiveLabel}, token ${ei + 1}`,
      expected: expSlice || '(end of text)',
      found: fndSlice || '(end of text)',
    };
  }
  return undefined;
}

function joinFragmentText(prev: string, next: string): { text: string; hyphenJoined: boolean } {
  const prevTrim = prev.replace(/\s+$/g, '');
  const nextTrim = next.replace(/^\s+/g, '');
  if (!prevTrim) return { text: next, hyphenJoined: false };
  if (!nextTrim) return { text: prev, hyphenJoined: false };
  if (/[\u002D\u2010\u2011]$/.test(prevTrim) && /^[\p{L}\p{N}]/u.test(nextTrim)) {
    return { text: `${prevTrim}${nextTrim}`, hyphenJoined: true };
  }
  return { text: `${prev} ${next}`, hyphenJoined: false };
}

function rejoinFragmentBlocks(blocks: ViewerBlockSnapshot[]): MergedBlock[] {
  const out: MergedBlock[] = [];
  for (const blk of blocks) {
    const prev = out[out.length - 1];
    const canJoin =
      prev !== undefined &&
      prev.kind === blk.kind &&
      blk.sourceAnchor !== undefined &&
      prev.sourceAnchor === blk.sourceAnchor &&
      ((prev.fragmentIndex !== undefined && blk.fragmentIndex !== undefined && blk.fragmentIndex > prev.fragmentIndex) ||
        (prev.fragmentIndex === undefined && blk.fragmentIndex === undefined));
    if (canJoin && prev) {
      const prevRaw = prev.text;
      const joined = joinFragmentText(prevRaw, blk.text);
      if (
        !joined.hyphenJoined &&
        !/\s$/.test(prevRaw) &&
        !/^\s/.test(blk.text) &&
        /[\p{L}\p{N}.,'/]$/u.test(prevRaw) &&
        /^[\p{L}\p{N}.,'/]/u.test(blk.text)
      ) {
        const prevToks = tokenize(prevRaw);
        const tail = prevRaw.match(/\S+$/)?.[0] ?? '';
        const head = blk.text.match(/^\S+/)?.[0] ?? '';
        const mergedToks = tokenize(`${tail}${head}`);
        if (prevToks.length > 0 && mergedToks.length > 0) {
          prev.splitBoundaries ??= [];
          prev.splitBoundaries.push({ tokIdx: prevToks.length - 1, joined: mergedToks });
        }
      }
      prev.text = joined.text;
      if (blk.symbolCount) prev.symbolCount = (prev.symbolCount ?? 0) + blk.symbolCount;
      if (blk.symbols && blk.symbols.length > 0) prev.symbols = [...(prev.symbols ?? []), ...blk.symbols];
      if (!prev.listMarker && blk.listMarker) prev.listMarker = blk.listMarker;
      if (!prev.noteNumber && blk.noteNumber) prev.noteNumber = blk.noteNumber;
      if (blk.customMark) prev.customMark = true;
      if (blk.fragmentIndex !== undefined) prev.fragmentIndex = blk.fragmentIndex;
    } else {
      out.push({ ...blk, ...(blk.symbols ? { symbols: [...blk.symbols] } : {}) });
    }
  }
  return out;
}

function mathAttr(el: XmlElement, localName: string): string | undefined {
  return attribute(el, M_NS, localName) ?? [...el.attributes].find(([k]) => k === localName)?.[1];
}

function normalizeMathStr(raw: string): string {
  return raw
    .normalize('NFKC')
    .replace(/[\s\u00a0]+/g, '')
    .replace(/[\u2010\u2011\u2013\u2212]/g, '-')
    .toLowerCase();
}

/** Independent OMML walker extracting structural math expressions containing m:d, m:rad, or m:nary. */
function collectStructuralMathExprs(root: XmlElement): string[] {
  const exprs: string[] = [];
  const renderNode = (el: XmlElement, state: { structural: boolean }): string => {
    if (el.ns === M_NS) {
      if (el.name.endsWith('Pr')) return '';
      if (el.name === 't') return el.text;
      if (el.name === 'd') {
        state.structural = true;
        const dPr = child(el, M_NS, 'dPr');
        const begChr = (dPr && child(dPr, M_NS, 'begChr') && mathAttr(child(dPr, M_NS, 'begChr')!, 'val')) ?? '(';
        const endChr = (dPr && child(dPr, M_NS, 'endChr') && mathAttr(child(dPr, M_NS, 'endChr')!, 'val')) ?? ')';
        const sepChr = (dPr && child(dPr, M_NS, 'sepChr') && mathAttr(child(dPr, M_NS, 'sepChr')!, 'val')) ?? '|';
        const parts = el.children.filter((c) => c.ns === M_NS && c.name === 'e').map((e) => renderNode(e, state));
        return `${begChr}${parts.join(sepChr)}${endChr}`;
      }
      if (el.name === 'rad') {
        state.structural = true;
        const radPr = child(el, M_NS, 'radPr');
        const degHideEl = radPr && child(radPr, M_NS, 'degHide');
        const degHidden = degHideEl !== undefined && (mathAttr(degHideEl, 'val') ?? '1') !== '0';
        const degEl = child(el, M_NS, 'deg');
        const deg = !degHidden && degEl ? renderNode(degEl, state) : '';
        const body = child(el, M_NS, 'e') ? renderNode(child(el, M_NS, 'e')!, state) : '';
        return `${deg}√${body}`;
      }
      if (el.name === 'nary') {
        state.structural = true;
        const naryPr = child(el, M_NS, 'naryPr');
        const chrEl = naryPr && child(naryPr, M_NS, 'chr');
        const chr = (chrEl && mathAttr(chrEl, 'val')) ?? '∫';
        const subEl = child(el, M_NS, 'sub');
        const supEl = child(el, M_NS, 'sup');
        const bodyEl = child(el, M_NS, 'e');
        const sub = subEl ? renderNode(subEl, state) : '';
        const sup = supEl ? renderNode(supEl, state) : '';
        const body = bodyEl ? renderNode(bodyEl, state) : '';
        return `${chr}${sub}${sup}${body}`;
      }
    }
    if (el.ns === W && el.name === 'r' && isRunHidden(el)) return '';
    if (el.ns === W && (el.name === 'rPr' || el.name === 'pPr')) return '';
    if (el.ns === W && (el.name === 't' || el.name === 'delText')) return el.text;
    return el.children.map((c) => renderNode(c, state)).join('');
  };
  const walk = (el: XmlElement): void => {
    if (el.ns === MC_NS && el.name === 'AlternateContent') {
      const pick = el.children.find((c) => c.ns === MC_NS && c.name === 'Choice') ?? el.children.find((c) => c.ns === MC_NS && c.name === 'Fallback');
      if (pick) for (const c of pick.children) walk(c);
      return;
    }
    if (el.ns === W && el.name === 'r' && isRunHidden(el)) return;
    if (el.ns === M_NS && el.name === 'oMath') {
      const state = { structural: false };
      const text = renderNode(el, state);
      const norm = normalizeMathStr(text);
      if (state.structural && norm.length > 0) exprs.push(norm);
      return;
    }
    for (const c of el.children) walk(c);
  };
  walk(root);
  return exprs;
}

interface NoteRefInfo {
  id: string;
  sectionIndex: number;
  customMark: boolean;
}

function scanSectionNoteState(bodyEl: XmlElement | undefined): {
  secFnPr: NotePrSpec[];
  secEnPr: NotePrSpec[];
  fnRefs: NoteRefInfo[];
  enRefs: NoteRefInfo[];
} {
  const secFnPr: NotePrSpec[] = [];
  const secEnPr: NotePrSpec[] = [];
  const fnRefs: NoteRefInfo[] = [];
  const enRefs: NoteRefInfo[] = [];
  const seenFn = new Set<string>();
  const seenEn = new Set<string>();
  if (!bodyEl) return { secFnPr, secEnPr, fnRefs, enRefs };

  const scanRefs = (el: XmlElement, secIdx: number): void => {
    if (el.ns === MC_NS && el.name === 'AlternateContent') {
      const pick = el.children.find((c) => c.ns === MC_NS && c.name === 'Choice') ?? el.children.find((c) => c.ns === MC_NS && c.name === 'Fallback');
      if (pick) for (const c of pick.children) scanRefs(c, secIdx);
      return;
    }
    if (el.ns === W && el.name === 'footnoteReference') {
      const id = attribute(el, W, 'id') ?? '';
      if (id && !seenFn.has(id)) {
        seenFn.add(id);
        const cm = attribute(el, W, 'customMarkFollows');
        const customMark = cm !== undefined && cm !== '0' && cm !== 'false' && cm !== 'off';
        fnRefs.push({ id, sectionIndex: secIdx, customMark });
      }
      return;
    }
    if (el.ns === W && el.name === 'endnoteReference') {
      const id = attribute(el, W, 'id') ?? '';
      if (id && !seenEn.has(id)) {
        seenEn.add(id);
        const cm = attribute(el, W, 'customMarkFollows');
        const customMark = cm !== undefined && cm !== '0' && cm !== 'false' && cm !== 'off';
        enRefs.push({ id, sectionIndex: secIdx, customMark });
      }
      return;
    }
    for (const c of el.children) scanRefs(c, secIdx);
  };

  let curSec = 0;
  const walkBlocks = (children: XmlElement[]): void => {
    for (const el of children) {
      if (is(el, W, 'sectPr')) {
        secFnPr[curSec] = readNotePr(el, 'footnotePr');
        secEnPr[curSec] = readNotePr(el, 'endnotePr');
        continue;
      }
      if (is(el, W, 'sdt')) {
        const content = child(el, W, 'sdtContent');
        if (content) walkBlocks(content.children);
        continue;
      }
      if (is(el, W, 'sdtContent') || is(el, W, 'customXml') || is(el, W, 'ins') || is(el, W, 'del')) {
        walkBlocks(el.children);
        continue;
      }
      if (el.ns === MC_NS && el.name === 'AlternateContent') {
        const pick =
          el.children.find((c) => c.ns === MC_NS && c.name === 'Choice') ??
          el.children.find((c) => c.ns === MC_NS && c.name === 'Fallback');
        if (pick) walkBlocks(pick.children);
        continue;
      }
      scanRefs(el, curSec);
      if (is(el, W, 'p')) {
        const pPr = child(el, W, 'pPr');
        const sect = pPr && child(pPr, W, 'sectPr');
        if (sect) {
          secFnPr[curSec] = readNotePr(sect, 'footnotePr');
          secEnPr[curSec] = readNotePr(sect, 'endnotePr');
          curSec += 1;
        }
      }
    }
  };
  walkBlocks(bodyEl.children);
  return { secFnPr, secEnPr, fnRefs, enRefs };
}

function firstCustomMarkSymbol(pkg: DocxPackage, main: string, relType: 'footnotes' | 'endnotes', id: string): string | undefined {
  const partName = pkg.relationshipsOfType(main, relType)[0]?.partName;
  if (!partName || !pkg.has(partName)) return undefined;
  const tag = relType === 'footnotes' ? 'footnote' : 'endnote';
  const noteEl = pkg.xml(partName).children.find((c) => is(c, W, tag) && attribute(c, W, 'id') === id);
  if (!noteEl) return undefined;
  let found = '';
  const walk = (el: XmlElement): void => {
    if (found) return;
    if (el.ns === W && (el.name === 'rPr' || el.name === 'pPr')) return;
    if (el.ns === W && el.name === 't' && el.text.trim()) {
      found = el.text.trim()[0]!;
      return;
    }
    for (const c of el.children) walk(c);
  };
  walk(noteEl);
  return found && !/[\p{L}\p{N}]/u.test(found) ? found : undefined;
}

/** Check laid-out viewer pages against the verified static redline `.docx`. */
export async function checkViewerPages(input: ViewerCheckInput): Promise<CheckReport> {
  let failure: CheckFailure | undefined;
  let note: string | undefined;

  try {
    const pkg = await DocxPackage.open(input.staticRedline);
    const reading = readStories(pkg, 'all', 'static', undefined, true);

    const main = pkg.mainDocumentPart();
    const docXml = pkg.xml(main);
    const bodyEl = child(docXml, W, 'body');
    const settingsNotePr = readSettingsNotePr(pkg, main);
    const { secFnPr, secEnPr, fnRefs, enRefs } = scanSectionNoteState(bodyEl);
    const evenAndOdd = readEvenAndOddHeaders(pkg, main);

    const expBodyWithNums: string[] = [];
    const expBodyWordCount = { count: 0 };
    const textboxParts: string[] = [];
    const expectedTextboxGroups: string[][] = [];
    const footnoteStories: { id: string; text: string }[] = [];
    const endnoteStories: { id: string; text: string }[] = [];
    const expectedNumbers: string[] = [];
    const expectedSymbols: string[] = [];
    let expectedUnderlinedTabs = 0;
    const fnStoryCount = { count: 0 };
    const enStoryCount = { count: 0 };

    for (const story of reading.stories) {
      if (story.kind === 'body') {
        for (const para of story.details) {
          const vis = visibleParaText(para);
          const toks = tokenize(vis.text);
          const fullyVanished = !!para.markHidden && vis.text.trim() === '' && vis.symbols.length === 0;
          if (!fullyVanished && para.number && !isBulletMarker(para.number)) {
            const normNum = normalizeMarker(para.number);
            expectedNumbers.push(normNum);
            expBodyWithNums.push(`${NUM_SENTINEL_PREFIX}${normNum}`);
          }
          expBodyWithNums.push(...toks);
          expBodyWordCount.count += toks.length;
          expectedSymbols.push(...vis.symbols);
          expectedUnderlinedTabs += vis.underlinedTabs;
        }
      } else if (story.kind === 'text box' && story.key.startsWith('body')) {
        let curBox: string[] = [];
        const flushExpBox = (): void => {
          if (curBox.length > 0) expectedTextboxGroups.push(curBox);
          curBox = [];
        };
        for (const para of story.details) {
          if (para.text === MARK.textBox) {
            flushExpBox();
            continue;
          }
          const vis = visibleParaText(para);
          textboxParts.push(vis.text);
          curBox.push(...tokenize(vis.text));
          expectedSymbols.push(...vis.symbols);
          expectedUnderlinedTabs += vis.underlinedTabs;
        }
        flushExpBox();
      } else if (story.kind === 'footnote' && story.key.startsWith('footnote/')) {
        fnStoryCount.count += 1;
        const noteId = story.key.slice('footnote/'.length);
        const parts: string[] = [];
        for (const para of story.details) {
          const vis = visibleParaText(para);
          parts.push(vis.text);
          expectedSymbols.push(...vis.symbols);
          expectedUnderlinedTabs += vis.underlinedTabs;
        }
        footnoteStories.push({ id: noteId, text: parts.join(' ') });
      } else if (story.kind === 'endnote' && story.key.startsWith('endnote/')) {
        enStoryCount.count += 1;
        const noteId = story.key.slice('endnote/'.length);
        const parts: string[] = [];
        for (const para of story.details) {
          const vis = visibleParaText(para);
          parts.push(vis.text);
          expectedSymbols.push(...vis.symbols);
          expectedUnderlinedTabs += vis.underlinedTabs;
        }
        endnoteStories.push({ id: noteId, text: parts.join(' ') });
      }
    }

    // Rejoin PaginationEngine-split fragments across page boundaries by sourceAnchor + fragmentIndex.
    const flatNonHf: ViewerBlockSnapshot[] = [];
    const domHeaderTokens = new Set<string>();
    const domFooterTokens = new Set<string>();
    const domFnPages: number[] = [];
    const domEnPages: number[] = [];
    for (const page of input.pages) {
      for (const blk of page.blocks) {
        if (blk.kind === 'header') {
          for (const tok of tokenize(blk.text)) domHeaderTokens.add(tok);
        } else if (blk.kind === 'footer') {
          for (const tok of tokenize(blk.text)) domFooterTokens.add(tok);
        } else {
          flatNonHf.push(blk);
          if (blk.kind === 'footnote') domFnPages.push(page.page);
          if (blk.kind === 'endnote') domEnPages.push(page.page);
        }
      }
    }
    const mergedBlocks = rejoinFragmentBlocks(flatNonHf);

    const fndBodyWithNums: string[] = [];
    const bodySplitRejoins = new Map<number, SplitRejoin>();
    const domTextboxParts: string[] = [];
    const domTextboxGroupsMap = new Map<string, string[]>();
    const domTextboxGroups: string[][] = [];
    let nextDomTbKey = 0;
    const domFootnoteParts: string[] = [];
    const domEndnoteParts: string[] = [];
    const domNumbers: string[] = [];
    const domFnBlocks: ViewerBlockSnapshot[] = [];
    const domFnPagesMerged: number[] = [];
    const fnBlockById = new Map<string, ViewerBlockSnapshot>();
    const domEnBlocks: ViewerBlockSnapshot[] = [];
    const domEnPagesMerged: number[] = [];
    const enBlockById = new Map<string, ViewerBlockSnapshot>();
    const domSymbolsArr: string[] = [];
    let domSymbolCount = 0;
    let sawSymbolsArray = false;
    let fnSeenIdx = 0;
    let enSeenIdx = 0;

    for (const blk of mergedBlocks) {
      domSymbolCount += blk.symbolCount ?? 0;
      if (blk.symbols && blk.symbols.length > 0) {
        sawSymbolsArray = true;
        domSymbolsArr.push(...blk.symbols);
      }
      switch (blk.kind) {
        case 'body': {
          const toks = tokenize(blk.text);
          if (blk.listMarker && !isBulletMarker(blk.listMarker)) {
            const normNum = normalizeMarker(blk.listMarker);
            domNumbers.push(normNum);
            fndBodyWithNums.push(`${NUM_SENTINEL_PREFIX}${normNum}`);
          }
          const baseIdx = fndBodyWithNums.length;
          if (blk.splitBoundaries) {
            for (const sb of blk.splitBoundaries) {
              bodySplitRejoins.set(baseIdx + sb.tokIdx, { consume: 2, joined: sb.joined });
            }
          }
          fndBodyWithNums.push(...toks);
          break;
        }
        case 'textbox': {
          domTextboxParts.push(blk.text);
          const toks = tokenize(blk.text);
          if (toks.length > 0) {
            const key = blk.boxId ?? `__idx_${nextDomTbKey++}`;
            let grp = domTextboxGroupsMap.get(key);
            if (!grp) {
              grp = [];
              domTextboxGroupsMap.set(key, grp);
              domTextboxGroups.push(grp);
            }
            grp.push(...toks);
          }
          break;
        }
        case 'footnote': {
          const pg = domFnPages[fnSeenIdx++] ?? -1;
          domFootnoteParts.push(blk.text);
          if (blk.noteId && fnBlockById.has(blk.noteId)) {
            const existing = fnBlockById.get(blk.noteId)!;
            existing.text = `${existing.text} ${blk.text}`;
            if (!existing.noteNumber && blk.noteNumber) existing.noteNumber = blk.noteNumber;
            if (blk.customMark) existing.customMark = true;
          } else {
            const copy = { ...blk };
            if (copy.noteId) fnBlockById.set(copy.noteId, copy);
            domFnBlocks.push(copy);
            domFnPagesMerged.push(pg);
          }
          break;
        }
        case 'endnote': {
          const pg = domEnPages[enSeenIdx++] ?? -1;
          domEndnoteParts.push(blk.text);
          if (blk.noteId && enBlockById.has(blk.noteId)) {
            const existing = enBlockById.get(blk.noteId)!;
            existing.text = `${existing.text} ${blk.text}`;
            if (!existing.noteNumber && blk.noteNumber) existing.noteNumber = blk.noteNumber;
            if (blk.customMark) existing.customMark = true;
          } else {
            const copy = { ...blk };
            if (copy.noteId) enBlockById.set(copy.noteId, copy);
            domEnBlocks.push(copy);
            domEnPagesMerged.push(pg);
          }
          break;
        }
      }
    }

    const resolveNoteLabels = (
      refs: NoteRefInfo[],
      secPrs: NotePrSpec[],
      basePr: NotePrSpec,
      defaultFmt: string,
      domPages: number[],
      domBlocks: ViewerBlockSnapshot[],
      relType: 'footnotes' | 'endnotes',
      label: string,
    ): CheckFailure | undefined => {
      const expAuto: string[] = [];
      const fndAuto: string[] = [];
      const byId = new Map<string, { blk: ViewerBlockSnapshot; page: number }>();
      for (let i = 0; i < domBlocks.length; i++) {
        const b = domBlocks[i]!;
        if (b.noteId) byId.set(b.noteId, { blk: b, page: domPages[i] ?? -1 });
      }
      const baseFmt = basePr.numFmt ?? defaultFmt;
      const baseStart = basePr.numStart ?? 1;
      const baseRestart = basePr.numRestart ?? 'continuous';
      let counter = baseStart;
      let prevSec = -1;
      let prevPage = -1;
      for (let idx = 0; idx < refs.length; idx++) {
        const ref = refs[idx]!;
        const sp = secPrs[ref.sectionIndex] ?? {};
        const fmt = sp.numFmt ?? baseFmt;
        const start = sp.numStart ?? baseStart;
        const restart = sp.numRestart ?? baseRestart;
        const matched = byId.get(ref.id);
        const page = matched ? matched.page : (domPages[idx] ?? -1);
        const blk = matched ? matched.blk : domBlocks[idx];
        if (ref.sectionIndex !== prevSec) {
          for (let s = prevSec + 1; s <= ref.sectionIndex; s++) {
            const ssp = secPrs[s] ?? {};
            const sRestart = ssp.numRestart ?? baseRestart;
            const sStart = ssp.numStart ?? baseStart;
            if (s === 0 || sRestart === 'eachSect' || sRestart === 'eachPage' || ssp.numStart !== undefined) {
              counter = sStart;
            }
          }
          prevSec = ref.sectionIndex;
          prevPage = page;
        } else if (restart === 'eachPage' && page !== prevPage) {
          counter = start;
          prevPage = page;
        }
        if (ref.customMark) {
          if (blk?.noteNumber) {
            return {
              message: `A custom-marked ${label} unexpectedly shows an automatic number.`,
              where: `${label} ${idx + 1}`,
              expected: '(custom mark only)',
              found: blk.noteNumber,
            };
          }
          const customSym = firstCustomMarkSymbol(pkg, main, relType, ref.id);
          if (customSym && blk && !blk.text.includes(customSym)) {
            return {
              message: `A custom-marked ${label} is missing its mark on screen.`,
              where: `${label} ${idx + 1}`,
              expected: customSym,
              found: blk.text.slice(0, 24) || '(empty)',
            };
          }
        } else {
          expAuto.push(normalizeMarker(formatNoteNum(counter++, fmt)));
          if (blk?.noteNumber) fndAuto.push(normalizeMarker(blk.noteNumber));
        }
      }
      return firstSequenceMismatch(expAuto, fndAuto, `${label} numbers`);
    };

    const compareNoteTexts = (
      stories: { id: string; text: string }[],
      domParts: string[],
      blockById: Map<string, ViewerBlockSnapshot>,
      label: string,
    ): CheckFailure | undefined => {
      if (
        stories.length > 0 &&
        stories.length === blockById.size &&
        stories.every((s) => blockById.has(s.id))
      ) {
        for (const s of stories) {
          const domText = blockById.get(s.id)!.text;
          const fail = firstSequenceMismatch(tokenize(s.text), tokenize(domText), label);
          if (fail) return fail;
        }
        return undefined;
      }
      return firstSequenceMismatch(
        tokenize(stories.map((s) => s.text).join(' ')),
        tokenize(domParts.join(' ')),
        label,
      );
    };

    const expFn = tokenize(footnoteStories.map((s) => s.text).join(' '));
    const expEn = tokenize(endnoteStories.map((s) => s.text).join(' '));
    const expTb = tokenize(textboxParts.join(' '));
    const fndTb = tokenize(domTextboxParts.join(' '));

    failure =
      firstSequenceMismatch(expBodyWithNums, fndBodyWithNums, 'main text', bodySplitRejoins) ??
      firstSequenceMismatch(expectedNumbers, domNumbers, 'clause numbers') ??
      resolveNoteLabels(fnRefs.slice(0, fnStoryCount.count), secFnPr, settingsNotePr.fn, 'decimal', domFnPagesMerged, domFnBlocks, 'footnotes', 'footnote') ??
      compareNoteTexts(footnoteStories, domFootnoteParts, fnBlockById, 'footnotes') ??
      resolveNoteLabels(enRefs.slice(0, enStoryCount.count), secEnPr, settingsNotePr.en, 'lowerRoman', domEnPagesMerged, domEnBlocks, 'endnotes', 'endnote') ??
      compareNoteTexts(endnoteStories, domEndnoteParts, enBlockById, 'endnotes');

    if (!failure) {
      if (expectedSymbols.length !== domSymbolCount) {
        failure = {
          message: 'The symbols on screen do not match the Word file.',
          where: 'symbols',
          expected: `${expectedSymbols.length} symbol${expectedSymbols.length === 1 ? '' : 's'}`,
          found: `${domSymbolCount} symbol${domSymbolCount === 1 ? '' : 's'}`,
        };
      } else if (sawSymbolsArray && expectedSymbols.length === domSymbolsArr.length) {
        for (let si = 0; si < expectedSymbols.length; si++) {
          if (expectedSymbols[si] !== domSymbolsArr[si]) {
            failure = {
              message: 'A symbol on screen does not match the Word file.',
              where: `symbol ${si + 1}`,
              expected: expectedSymbols[si]!,
              found: domSymbolsArr[si]!,
            };
            break;
          }
        }
      }
    }

    // Structural math expressions (m:d delimiters, m:rad roots, m:nary operators).
    if (!failure) {
      const mathExprs = collectStructuralMathExprs(docXml);
      if (mathExprs.length > 0) {
        const renderedMathPool = normalizeMathStr(
          mergedBlocks.filter((b) => b.kind === 'body' || b.kind === 'textbox').map((b) => b.text).join(' '),
        );
        let searchFrom = 0;
        for (let mi = 0; mi < mathExprs.length; mi++) {
          const expr = mathExprs[mi]!;
          const foundAt = renderedMathPool.indexOf(expr, searchFrom);
          if (foundAt < 0) {
            failure = {
              message: 'A formula on screen is missing brackets, roots, or operators from the Word file.',
              where: `formula ${mi + 1}`,
              expected: expr,
              found: renderedMathPool.slice(Math.max(0, searchFrom), Math.max(0, searchFrom) + 40) || '(missing)',
            };
            break;
          }
          searchFrom = foundAt + expr.length;
        }
      }
    }

    // Body-anchored text boxes (order-independent across boxes; words within each box stay in order).
    if (!failure && expTb.length > 0) {
      if (expectedTextboxGroups.length > 0 && domTextboxGroups.length > 0) {
        const used = new Set<number>();
        const unmatched: string[][] = [];
        const arrEq = (a: string[], b: string[]): boolean => a.length === b.length && a.every((v, idx) => v === b[idx]);
        for (const expBox of expectedTextboxGroups) {
          const exactIdx = domTextboxGroups.findIndex((db, di) => !used.has(di) && arrEq(db, expBox));
          if (exactIdx >= 0) {
            used.add(exactIdx);
          } else {
            unmatched.push(expBox);
          }
        }
        if (unmatched.length > 0) {
          // Fall back to token-bag check against remaining textbox/body pool when a grouped box combines multiple shapes.
          const pool = new Map<string, number>();
          for (let di = 0; di < domTextboxGroups.length; di++) {
            if (used.has(di)) continue;
            for (const t of domTextboxGroups[di]!) pool.set(t, (pool.get(t) ?? 0) + 1);
          }
          for (const t of fndBodyWithNums) {
            if (!t.startsWith(NUM_SENTINEL_PREFIX)) pool.set(t, (pool.get(t) ?? 0) + 1);
          }
          const missing: string[] = [];
          for (const expBox of unmatched) {
            for (const t of expBox) {
              const left = pool.get(t) ?? 0;
              if (left > 0) pool.set(t, left - 1);
              else missing.push(t);
            }
          }
          if (missing.length > 0) {
            failure = {
              message: 'Text box words on screen do not match the Word file.',
              where: 'text boxes',
              expected: unmatched[0]!.slice(0, 8).join(' '),
              found: missing.slice(0, 8).join(' '),
            };
          }
        }
      } else {
        const renderedPool = new Map<string, number>();
        for (const t of fndTb) renderedPool.set(t, (renderedPool.get(t) ?? 0) + 1);
        for (const t of fndBodyWithNums) {
          if (!t.startsWith(NUM_SENTINEL_PREFIX)) renderedPool.set(t, (renderedPool.get(t) ?? 0) + 1);
        }
        const missing: string[] = [];
        for (const t of expTb) {
          const left = renderedPool.get(t) ?? 0;
          if (left > 0) renderedPool.set(t, left - 1);
          else missing.push(t);
        }
        if (missing.length > 0) {
          failure = {
            message: 'Text box words on screen do not match the Word file.',
            where: 'text boxes',
            expected: expTb.slice(0, 8).join(' '),
            found: missing.slice(0, 8).join(' '),
          };
        }
      }
    }

    // Item 1: underlined tabs must render with a visible bottom line.
    if (!failure && expectedUnderlinedTabs > 0 && input.pages.some((p) => p.underlinedTabs !== undefined)) {
      const domUnderlinedTabs = input.pages.reduce((sum, p) => sum + (p.underlinedTabs ?? 0), 0);
      if (domUnderlinedTabs < expectedUnderlinedTabs) {
        failure = {
          message: 'Underlined tabs did not render with a visible line.',
          where: 'underlined tabs',
          expected: `${expectedUnderlinedTabs} underlined tab${expectedUnderlinedTabs === 1 ? '' : 's'}`,
          found: `${domUnderlinedTabs} underlined tab${domUnderlinedTabs === 1 ? '' : 's'}`,
        };
      }
    }

    // Item 2: fail if any visible text falls outside the page boundary.
    if (!failure) {
      for (const page of input.pages) {
        const first = page.offPageTexts?.[0];
        if (first) {
          failure = {
            message: `Text falls outside the page boundary on page ${page.page}.`,
            where: `page ${page.page} (${first.side})`,
            expected: 'inside page bounds',
            found: first.text,
          };
          break;
        }
      }
    }

    // Running headers & footers: ignore PAGE/NUMPAGES/SECTIONPAGES and repeated pages;
    // when sectionIndex metadata is present, compare page-by-page in BOTH directions (missing and extra).
    if (!failure && input.pages.length > 0) {
      const relMap = new Map(pkg.relationships(main).map((r) => [r.id, r.partName]));
      const sectEls: XmlElement[] = [];
      if (bodyEl) {
        const walkSectBlocks = (children: XmlElement[]): void => {
          for (const el of children) {
            if (is(el, W, 'p')) {
              const pPr = child(el, W, 'pPr');
              const s = pPr && child(pPr, W, 'sectPr');
              if (s) sectEls.push(s);
            } else if (is(el, W, 'sectPr')) {
              sectEls.push(el);
            } else if (is(el, W, 'sdt')) {
              const content = child(el, W, 'sdtContent');
              if (content) walkSectBlocks(content.children);
            } else if (is(el, W, 'sdtContent') || is(el, W, 'customXml') || is(el, W, 'ins') || is(el, W, 'del')) {
              walkSectBlocks(el.children);
            } else if (el.ns === MC_NS && el.name === 'AlternateContent') {
              const pick =
                el.children.find((c) => c.ns === MC_NS && c.name === 'Choice') ??
                el.children.find((c) => c.ns === MC_NS && c.name === 'Fallback');
              if (pick) walkSectBlocks(pick.children);
            }
          }
        };
        walkSectBlocks(bodyEl.children);
      }

      type HfSlots = { default?: string; first?: string; even?: string };
      const sectionStates: {
        titlePg: boolean;
        header: HfSlots;
        footer: HfSlots;
        pageWidthPt: number;
        marginLeftPt: number;
        marginRightPt: number;
      }[] = [];
      const curHeader: HfSlots = {};
      const curFooter: HfSlots = {};
      for (const s of sectEls) {
        const titlePgEl = child(s, W, 'titlePg');
        const tpVal = titlePgEl ? (attribute(titlePgEl, W, 'val') ?? '1') : '0';
        const titlePg = titlePgEl !== undefined && tpVal !== '0' && tpVal !== 'false';
        const pgSz = child(s, W, 'pgSz');
        const pgW = pgSz ? Number(attribute(pgSz, W, 'w')) : NaN;
        const pageWidthPt = Number.isFinite(pgW) && pgW > 0 ? pgW / 20 : 612;
        const pgMar = child(s, W, 'pgMar');
        const mL = pgMar ? Number(attribute(pgMar, W, 'left')) : NaN;
        const mR = pgMar ? Number(attribute(pgMar, W, 'right')) : NaN;
        const marginLeftPt = Number.isFinite(mL) ? mL / 20 : 72;
        const marginRightPt = Number.isFinite(mR) ? mR / 20 : 72;
        for (const ref of s.children) {
          if (!is(ref, W, 'headerReference') && !is(ref, W, 'footerReference')) continue;
          const ty = attribute(ref, W, 'type') ?? 'default';
          if (ty !== 'default' && ty !== 'first' && ty !== 'even') continue;
          const rid = [...ref.attributes].find(([k]) => k.startsWith(`${NS.r}|`))?.[1];
          const target = rid ? relMap.get(rid) : undefined;
          if (!target) continue;
          if (ref.name === 'headerReference') curHeader[ty] = target;
          else curFooter[ty] = target;
        }
        sectionStates.push({ titlePg, header: { ...curHeader }, footer: { ...curFooter }, pageWidthPt, marginLeftPt, marginRightPt });
      }

      const tokenCache = new Map<string, string[]>();
      const partTokens = (
        partName: string | undefined,
        sec: { pageWidthPt: number; marginLeftPt: number; marginRightPt: number },
      ): string[] => {
        if (!partName || !pkg.has(partName)) return [];
        const key = `${partName}@${Math.round(sec.pageWidthPt)}:${Math.round(sec.marginLeftPt)}:${Math.round(sec.marginRightPt)}`;
        let cached = tokenCache.get(key);
        if (!cached) {
          cached = tokenize(hfVisibleTextWithoutPageFields(pkg.xml(partName), sec.pageWidthPt, sec.marginLeftPt, sec.marginRightPt));
          tokenCache.set(key, cached);
        }
        return cached;
      };

      const diffBags = (expected: string[], found: string[]): { missing: string[]; extra: string[] } => {
        const counts = new Map<string, number>();
        for (const t of expected) counts.set(t, (counts.get(t) ?? 0) + 1);
        const extra: string[] = [];
        for (const t of found) {
          const left = counts.get(t) ?? 0;
          if (left > 0) counts.set(t, left - 1);
          else extra.push(t);
        }
        const missing: string[] = [];
        for (const [t, left] of counts) {
          for (let k = 0; k < left; k++) missing.push(t);
        }
        return { missing, extra };
      };

      const hasPageSectionMeta = input.pages.some((p) => p.sectionIndex !== undefined);
      if (hasPageSectionMeta && sectionStates.length > 0) {
        for (const page of input.pages) {
          if (page.isSectionFiller) continue;
          const secIdx = Math.max(0, Math.min(page.sectionIndex ?? 0, sectionStates.length - 1));
          const sec = sectionStates[secIdx]!;
          const isFirst = (page.pageInSection ?? 1) === 1;
          const dispNum = page.displayedPageNumber && /^\d+$/.test(page.displayedPageNumber)
            ? Number(page.displayedPageNumber)
            : page.page;
          const isEven = dispNum % 2 === 0;
          for (const kind of ['header', 'footer'] as const) {
            const slots = kind === 'header' ? sec.header : sec.footer;
            const slot: keyof HfSlots = isFirst && sec.titlePg ? 'first' : evenAndOdd && isEven ? 'even' : 'default';
            const expected = partTokens(slots[slot], sec);
            const found = tokenize(page.blocks.filter((b) => b.kind === kind).map((b) => b.text).join(' '));
            const { missing, extra } = diffBags(expected, found);
            if (missing.length > 0 || extra.length > 0) {
              failure = {
                message:
                  extra.length > 0 && missing.length === 0
                    ? `A running ${kind} on page ${page.page} has unexpected words.`
                    : `A running ${kind} on page ${page.page} does not match the Word file.`,
                where: `${kind}, page ${page.page}`,
                expected: expected.slice(0, 8).join(' ') || '(empty)',
                found: found.slice(0, 8).join(' ') || '(empty)',
              };
              break;
            }
          }
          if (failure) break;
        }
      } else if (sectionStates.length > 0) {
        const lastSec = sectionStates[sectionStates.length - 1]!;
        const required = new Map<'header' | 'footer', string>();
        for (const kind of ['header', 'footer'] as const) {
          const slots = kind === 'header' ? lastSec.header : lastSec.footer;
          if (lastSec.titlePg) {
            if (slots.first) required.set(kind, slots.first);
            else if (sectEls.length === 1 && input.pages.length > 1 && slots.default) {
              required.set(kind, slots.default);
            }
          } else if (slots.default) {
            required.set(kind, slots.default);
          }
        }
        for (const [kind, part] of required) {
          const toks = partTokens(part, lastSec);
          const pool = kind === 'header' ? domHeaderTokens : domFooterTokens;
          const missing = toks.filter((t) => !pool.has(t));
          if (missing.length > 0 && toks.length > 0) {
            failure = {
              message: `A running ${kind} on screen is missing words from the Word file.`,
              where: kind,
              expected: toks.slice(0, 8).join(' '),
              found: `missing: ${missing.slice(0, 8).join(' ')}`,
            };
            break;
          }
        }
      }
    }

    if (!failure) {
      note = `${expBodyWordCount.count} main words/figures, ${expectedNumbers.length} clause numbers, ${expFn.length} footnote words, and ${expEn.length} endnote words matched across ${input.pages.length} page${input.pages.length === 1 ? '' : 's'}.`;
    }
  } catch (error) {
    failure = {
      message: error instanceof PackageError ? error.message : `The viewer check could not be completed (${error instanceof Error ? error.message : String(error)}).`,
    };
  }

  const check: CheckResult = failure
    ? { id: 'viewer-complete', title: CHECK_TITLES['viewer-complete'], passed: false, failure }
    : { id: 'viewer-complete', title: CHECK_TITLES['viewer-complete'], passed: true, note };
  return { output: 'viewer', passed: check.passed, checks: [check] };
}
