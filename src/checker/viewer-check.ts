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
  noteNumber?: string;
  sourceAnchor?: string;
  fragmentIndex?: number;
}

export interface ViewerPageSnapshot {
  page: number;
  blocks: ViewerBlockSnapshot[];
  sectionIndex?: number;
  pageInSection?: number;
  displayedPageNumber?: string;
  isSectionFiller?: boolean;
}

export interface ViewerCheckInput {
  /** The static redline Word file that passed the Checker. */
  staticRedline: Uint8Array;
  /** Ordered snapshot of the laid-out `.page-box` elements shown on screen. */
  pages: ViewerPageSnapshot[];
}

const W = NS.w;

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

const TOKEN_RE = /[\p{L}\p{N}]+(?:[.,'/-][\p{L}\p{N}]+)*|[$£€%¶]/gu;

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

function visibleParaText(para: Para): { text: string; symbols: number } {
  let out = '';
  let symbols = 0;
  const fieldStack: { inResult: boolean; instr: string; skipResult: boolean }[] = [];
  const txt = para.text;
  for (let i = 0; i < txt.length; ) {
    if (txt.startsWith(MARK.fieldBegin, i)) {
      fieldStack.push({ inResult: false, instr: '', skipResult: false });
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
      fieldStack.pop();
      i += MARK.fieldEnd.length;
      continue;
    }
    const spaceMarker = SPACE_MARKERS.find((m) => txt.startsWith(m, i));
    if (spaceMarker) {
      if (!fieldStack.some((f) => !f.inResult || f.skipResult)) out += ' ';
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
    if (fieldStack.some((f) => f.skipResult)) {
      i++;
      continue;
    }
    if ((code & CHAR.isText) !== 0) {
      out += ch;
    } else if (ch === '\t' || ch === '\n' || ch === ' ') {
      out += ' ';
    } else if (ch === '\u2011') {
      out += '-';
    } else if (ch === '⟦') {
      const end = txt.indexOf('⟧', i);
      const token = end >= 0 ? txt.slice(i, end + 1) : '';
      if (token.startsWith('⟦symbol ')) {
        symbols += 1;
        out += ' ';
      }
      i = end >= 0 ? end + 1 : i + 1;
      continue;
    }
    i++;
  }
  return { text: out, symbols };
}

function formatNoteNum(n: number, fmt: string): string {
  if (fmt === 'decimal') return String(n);
  if (fmt === 'decimalZero') return n < 10 ? `0${n}` : String(n);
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

function readNoteFormats(pkg: DocxPackage, main: string): { fnFmt: string; enFmt: string } {
  let fnFmt = 'decimal';
  let enFmt = 'lowerRoman';
  const settingsPart = pkg.relationshipsOfType(main, 'settings')[0]?.partName;
  if (!settingsPart || !pkg.has(settingsPart)) return { fnFmt, enFmt };
  const root = pkg.xml(settingsPart);
  const fnPr = child(root, W, 'footnotePr');
  const enPr = child(root, W, 'endnotePr');
  const fnEl = fnPr && child(fnPr, W, 'numFmt');
  const enEl = enPr && child(enPr, W, 'numFmt');
  const fnVal = fnEl && attribute(fnEl, W, 'val');
  const enVal = enEl && attribute(enEl, W, 'val');
  if (fnVal) fnFmt = fnVal;
  if (enVal) enFmt = enVal;
  return { fnFmt, enFmt };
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

/** Extract visible text from a header/footer XML part, omitting PAGE/NUMPAGES/SECTIONPAGES cached results. */
function hfVisibleTextWithoutPageFields(root: XmlElement): string {
  const out: string[] = [];
  const stack: { inResult: boolean; instr: string; skipResult: boolean }[] = [];
  const isPageField = (instr: string): boolean => {
    const kw = instr.trim().split(/\s+/)[0]?.toUpperCase() ?? '';
    return kw === 'PAGE' || kw === 'NUMPAGES' || kw === 'SECTIONPAGES';
  };
  const walk = (el: XmlElement): void => {
    if (el.ns === W && ['rPr', 'pPr', 'tblPr', 'trPr', 'tcPr', 'bookmarkStart', 'bookmarkEnd'].includes(el.name)) return;
    if (el.ns === V_NS && el.name === 'shapetype') return;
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

function firstSequenceMismatch(
  expected: string[],
  found: string[],
  label: string,
): CheckFailure | undefined {
  const len = Math.max(expected.length, found.length);
  for (let i = 0; i < len; i++) {
    const exp = expected[i];
    const fnd = found[i];
    if (exp === fnd) continue;
    const isNumMismatch =
      (exp?.startsWith(NUM_SENTINEL_PREFIX) ?? false) ||
      (fnd?.startsWith(NUM_SENTINEL_PREFIX) ?? false);
    const effectiveLabel = isNumMismatch ? 'clause numbers' : label;
    const from = Math.max(0, i - 3);
    const expSlice = expected.slice(from, i + 6).map(formatTokenForReport).join(' ');
    const fndSlice = found.slice(from, i + 6).map(formatTokenForReport).join(' ');
    return {
      message: `The ${effectiveLabel} on screen does not match the Word file.`,
      where: `${effectiveLabel}, token ${i + 1}`,
      expected: expSlice || '(end of text)',
      found: fndSlice || '(end of text)',
    };
  }
  return undefined;
}

function joinFragmentText(prev: string, next: string): string {
  const prevTrim = prev.replace(/\s+$/g, '');
  const nextTrim = next.replace(/^\s+/g, '');
  if (!prevTrim) return next;
  if (!nextTrim) return prev;
  if (/[\u002D\u2010\u2011]$/.test(prevTrim) && /^[\p{L}\p{N}]/u.test(nextTrim)) {
    return `${prevTrim}${nextTrim}`;
  }
  return `${prev} ${next}`;
}

function rejoinFragmentBlocks(blocks: ViewerBlockSnapshot[]): ViewerBlockSnapshot[] {
  const out: ViewerBlockSnapshot[] = [];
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
      prev.text = joinFragmentText(prev.text, blk.text);
      if (blk.symbolCount) prev.symbolCount = (prev.symbolCount ?? 0) + blk.symbolCount;
      if (!prev.listMarker && blk.listMarker) prev.listMarker = blk.listMarker;
      if (!prev.noteNumber && blk.noteNumber) prev.noteNumber = blk.noteNumber;
      if (blk.fragmentIndex !== undefined) prev.fragmentIndex = blk.fragmentIndex;
    } else {
      out.push({ ...blk });
    }
  }
  return out;
}

/** Check laid-out viewer pages against the verified static redline `.docx`. */
export async function checkViewerPages(input: ViewerCheckInput): Promise<CheckReport> {
  let failure: CheckFailure | undefined;
  let note: string | undefined;

  try {
    const pkg = await DocxPackage.open(input.staticRedline);
    const reading = readStories(pkg, 'all', 'static');

    const main = pkg.mainDocumentPart();
    const { fnFmt, enFmt } = readNoteFormats(pkg, main);
    const evenAndOdd = readEvenAndOddHeaders(pkg, main);

    const expBodyWithNums: string[] = [];
    const expBodyWordCount = { count: 0 };
    const textboxParts: string[] = [];
    const footnoteParts: string[] = [];
    const endnoteParts: string[] = [];
    const expectedNumbers: string[] = [];
    const expectedFnNums: string[] = [];
    const expectedEnNums: string[] = [];
    let expectedSymbols = 0;
    let fnOrdinal = 0;
    let enOrdinal = 0;

    for (const story of reading.stories) {
      if (story.kind === 'body') {
        for (const para of story.details) {
          const vis = visibleParaText(para);
          const toks = tokenize(vis.text);
          const fullyVanished = !!para.markHidden && vis.text.trim() === '' && vis.symbols === 0;
          if (!fullyVanished && para.number && !isBulletMarker(para.number)) {
            const normNum = normalizeMarker(para.number);
            expectedNumbers.push(normNum);
            expBodyWithNums.push(`${NUM_SENTINEL_PREFIX}${normNum}`);
          }
          expBodyWithNums.push(...toks);
          expBodyWordCount.count += toks.length;
          expectedSymbols += vis.symbols;
        }
      } else if (story.kind === 'text box' && story.key.startsWith('body')) {
        for (const para of story.details) {
          const vis = visibleParaText(para);
          textboxParts.push(vis.text);
          expectedSymbols += vis.symbols;
        }
      } else if (story.kind === 'footnote' && story.key.startsWith('footnote/')) {
        fnOrdinal += 1;
        expectedFnNums.push(normalizeMarker(formatNoteNum(fnOrdinal, fnFmt)));
        for (const para of story.details) {
          const vis = visibleParaText(para);
          footnoteParts.push(vis.text);
          expectedSymbols += vis.symbols;
        }
      } else if (story.kind === 'endnote' && story.key.startsWith('endnote/')) {
        enOrdinal += 1;
        expectedEnNums.push(normalizeMarker(formatNoteNum(enOrdinal, enFmt)));
        for (const para of story.details) {
          const vis = visibleParaText(para);
          endnoteParts.push(vis.text);
          expectedSymbols += vis.symbols;
        }
      }
    }

    // Rejoin PaginationEngine-split fragments across page boundaries by sourceAnchor + fragmentIndex.
    const flatNonHf: ViewerBlockSnapshot[] = [];
    const domHeaderTokens = new Set<string>();
    const domFooterTokens = new Set<string>();
    for (const page of input.pages) {
      for (const blk of page.blocks) {
        if (blk.kind === 'header') {
          for (const tok of tokenize(blk.text)) domHeaderTokens.add(tok);
        } else if (blk.kind === 'footer') {
          for (const tok of tokenize(blk.text)) domFooterTokens.add(tok);
        } else {
          flatNonHf.push(blk);
        }
      }
    }
    const mergedBlocks = rejoinFragmentBlocks(flatNonHf);

    const fndBodyWithNums: string[] = [];
    const domTextboxParts: string[] = [];
    const domFootnoteParts: string[] = [];
    const domEndnoteParts: string[] = [];
    const domNumbers: string[] = [];
    const domFnNums: string[] = [];
    const domEnNums: string[] = [];
    let domSymbols = 0;

    for (const blk of mergedBlocks) {
      domSymbols += blk.symbolCount ?? 0;
      switch (blk.kind) {
        case 'body': {
          const toks = tokenize(blk.text);
          if (blk.listMarker && !isBulletMarker(blk.listMarker)) {
            const normNum = normalizeMarker(blk.listMarker);
            domNumbers.push(normNum);
            fndBodyWithNums.push(`${NUM_SENTINEL_PREFIX}${normNum}`);
          }
          fndBodyWithNums.push(...toks);
          break;
        }
        case 'textbox':
          domTextboxParts.push(blk.text);
          break;
        case 'footnote':
          domFootnoteParts.push(blk.text);
          if (blk.noteNumber) domFnNums.push(normalizeMarker(blk.noteNumber));
          break;
        case 'endnote':
          domEndnoteParts.push(blk.text);
          if (blk.noteNumber) domEnNums.push(normalizeMarker(blk.noteNumber));
          break;
      }
    }

    const expFn = tokenize(footnoteParts.join(' '));
    const fndFn = tokenize(domFootnoteParts.join(' '));
    const expEn = tokenize(endnoteParts.join(' '));
    const fndEn = tokenize(domEndnoteParts.join(' '));
    const expTb = tokenize(textboxParts.join(' '));
    const fndTb = tokenize(domTextboxParts.join(' '));

    failure =
      firstSequenceMismatch(expBodyWithNums, fndBodyWithNums, 'main text') ??
      firstSequenceMismatch(expectedNumbers, domNumbers, 'clause numbers') ??
      firstSequenceMismatch(expectedFnNums, domFnNums, 'footnote numbers') ??
      firstSequenceMismatch(expFn, fndFn, 'footnotes') ??
      firstSequenceMismatch(expectedEnNums, domEnNums, 'endnote numbers') ??
      firstSequenceMismatch(expEn, fndEn, 'endnotes');

    if (!failure && expectedSymbols !== domSymbols) {
      failure = {
        message: 'The symbols on screen do not match the Word file.',
        where: 'symbols',
        expected: `${expectedSymbols} symbol${expectedSymbols === 1 ? '' : 's'}`,
        found: `${domSymbols} symbol${domSymbols === 1 ? '' : 's'}`,
      };
    }

    // Body-anchored text boxes.
    if (!failure && expTb.length > 0) {
      if (fndTb.length > 0 && fndTb.length === expTb.length) {
        failure = firstSequenceMismatch(expTb, fndTb, 'text boxes');
      } else {
        const renderedPool = new Set<string>([...fndTb, ...fndBodyWithNums.filter((t) => !t.startsWith(NUM_SENTINEL_PREFIX))]);
        const missing = expTb.filter((t) => !renderedPool.has(t));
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

    // Running headers & footers: ignore PAGE/NUMPAGES/SECTIONPAGES and repeated pages;
    // when sectionIndex metadata is present, compare page-by-page in BOTH directions (missing and extra).
    if (!failure && input.pages.length > 0) {
      const bodyEl = child(pkg.xml(main), W, 'body');
      const relMap = new Map(pkg.relationships(main).map((r) => [r.id, r.partName]));
      const sectEls: XmlElement[] = [];
      if (bodyEl) {
        for (const el of bodyEl.children) {
          if (is(el, W, 'p')) {
            const pPr = child(el, W, 'pPr');
            const s = pPr && child(pPr, W, 'sectPr');
            if (s) sectEls.push(s);
          } else if (is(el, W, 'sectPr')) {
            sectEls.push(el);
          }
        }
      }

      type HfSlots = { default?: string; first?: string; even?: string };
      const sectionStates: { titlePg: boolean; header: HfSlots; footer: HfSlots }[] = [];
      const curHeader: HfSlots = {};
      const curFooter: HfSlots = {};
      for (const s of sectEls) {
        const titlePgEl = child(s, W, 'titlePg');
        const tpVal = titlePgEl ? (attribute(titlePgEl, W, 'val') ?? '1') : '0';
        const titlePg = titlePgEl !== undefined && tpVal !== '0' && tpVal !== 'false';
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
        sectionStates.push({ titlePg, header: { ...curHeader }, footer: { ...curFooter } });
      }

      const tokenCache = new Map<string, string[]>();
      const partTokens = (partName: string | undefined): string[] => {
        if (!partName || !pkg.has(partName)) return [];
        let cached = tokenCache.get(partName);
        if (!cached) {
          cached = tokenize(hfVisibleTextWithoutPageFields(pkg.xml(partName)));
          tokenCache.set(partName, cached);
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
            const expected = partTokens(slots[slot]);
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
          const toks = partTokens(part);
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
