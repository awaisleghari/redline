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
}

export interface ViewerPageSnapshot {
  page: number;
  blocks: ViewerBlockSnapshot[];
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

function visibleParaText(para: Para): string {
  let out = '';
  const fieldStack: { inResult: boolean; instr: string; skipResult: boolean }[] = [];
  const txt = para.text;
  for (let i = 0; i < txt.length; ) {
    if (txt.startsWith(MARK.fieldBegin, i)) {
      fieldStack.push({ inResult: false, instr: '', skipResult: false });
      i += MARK.fieldBegin.length;
      continue;
    }
    if (txt.startsWith(MARK.fieldResult, i)) {
      const top = fieldStack[fieldStack.length - 1];
      if (top) {
        top.inResult = true;
        top.skipResult = isPageNumberFieldInstr(top.instr);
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
      // Skip opaque non-text markers like ⟦object⟧, ⟦footnote⟧, ⟦symbol ...⟧.
      const end = txt.indexOf('⟧', i);
      i = end >= 0 ? end + 1 : i + 1;
      continue;
    }
    i++;
  }
  return out;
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
        const top = stack[stack.length - 1];
        if (top) {
          top.inResult = true;
          top.skipResult = isPageField(top.instr);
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
    if (el.ns === W && (el.name === 'tab' || el.name === 'br' || el.name === 'cr' || el.name === 'p' || el.name === 'tc')) {
      out.push(' ');
    }
    for (const c of el.children) walk(c);
  };
  walk(root);
  return out.join('');
}

function firstSequenceMismatch(
  expected: string[],
  found: string[],
  label: string,
): CheckFailure | undefined {
  const len = Math.max(expected.length, found.length);
  for (let i = 0; i < len; i++) {
    if (expected[i] === found[i]) continue;
    const from = Math.max(0, i - 3);
    const expSlice = expected.slice(from, i + 6).join(' ');
    const fndSlice = found.slice(from, i + 6).join(' ');
    return {
      message: `The ${label} on screen does not match the Word file.`,
      where: `${label}, token ${i + 1}`,
      expected: expSlice || '(end of text)',
      found: fndSlice || '(end of text)',
    };
  }
  return undefined;
}

/** Check laid-out viewer pages against the verified static redline `.docx`. */
export async function checkViewerPages(input: ViewerCheckInput): Promise<CheckReport> {
  let failure: CheckFailure | undefined;
  let note: string | undefined;

  try {
    const pkg = await DocxPackage.open(input.staticRedline);
    const reading = readStories(pkg, 'all', 'static');

    const bodyParts: string[] = [];
    const textboxParts: string[] = [];
    const footnoteParts: string[] = [];
    const endnoteParts: string[] = [];
    const expectedNumbers: string[] = [];

    for (const story of reading.stories) {
      if (story.kind === 'body') {
        for (const para of story.details) {
          bodyParts.push(visibleParaText(para));
          if (para.number && !isBulletMarker(para.number)) {
            expectedNumbers.push(normalizeMarker(para.number));
          }
        }
      } else if (story.kind === 'text box') {
        for (const para of story.details) textboxParts.push(visibleParaText(para));
      } else if (story.kind === 'footnote') {
        for (const para of story.details) footnoteParts.push(visibleParaText(para));
      } else if (story.kind === 'endnote') {
        for (const para of story.details) endnoteParts.push(visibleParaText(para));
      }
    }

    const domBodyParts: string[] = [];
    const domTextboxParts: string[] = [];
    const domFootnoteParts: string[] = [];
    const domEndnoteParts: string[] = [];
    const domHeaderTokens = new Set<string>();
    const domFooterTokens = new Set<string>();
    const domNumbers: string[] = [];

    for (const page of input.pages) {
      for (const blk of page.blocks) {
        switch (blk.kind) {
          case 'body':
            domBodyParts.push(blk.text);
            if (blk.listMarker && !isBulletMarker(blk.listMarker)) {
              domNumbers.push(normalizeMarker(blk.listMarker));
            }
            break;
          case 'textbox':
            domTextboxParts.push(blk.text);
            break;
          case 'footnote':
            domFootnoteParts.push(blk.text);
            break;
          case 'endnote':
            domEndnoteParts.push(blk.text);
            break;
          case 'header':
            for (const tok of tokenize(blk.text)) domHeaderTokens.add(tok);
            break;
          case 'footer':
            for (const tok of tokenize(blk.text)) domFooterTokens.add(tok);
            break;
        }
      }
    }

    const expBody = tokenize(bodyParts.join(' '));
    const fndBody = tokenize(domBodyParts.join(' '));
    const expFn = tokenize(footnoteParts.join(' '));
    const fndFn = tokenize(domFootnoteParts.join(' '));
    const expEn = tokenize(endnoteParts.join(' '));
    const fndEn = tokenize(domEndnoteParts.join(' '));
    const expTb = tokenize(textboxParts.join(' '));
    const fndTb = tokenize(domTextboxParts.join(' '));

    failure =
      firstSequenceMismatch(expBody, fndBody, 'main text') ??
      firstSequenceMismatch(expectedNumbers, domNumbers, 'clause numbers') ??
      firstSequenceMismatch(expFn, fndFn, 'footnotes') ??
      firstSequenceMismatch(expEn, fndEn, 'endnotes');

    // Text boxes: verify every expected text-box token appears (some layouts place
    // header/footer-anchored text boxes inside running bands, so fall back to checking
    // the full rendered page text when the textbox container count differs).
    if (!failure && expTb.length > 0) {
      if (fndTb.length > 0 && fndTb.length === expTb.length) {
        failure = firstSequenceMismatch(expTb, fndTb, 'text boxes');
      } else {
        const renderedPool = new Set<string>([...fndTb, ...fndBody, ...domHeaderTokens, ...domFooterTokens]);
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
    // verify non-empty in-force default header/footer words are not completely lost.
    if (!failure) {
      const main = pkg.mainDocumentPart();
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
      const inForceDef = new Map<'header' | 'footer', string>();
      const inForceFirst = new Map<'header' | 'footer', string>();
      const checkHfTokenSet = (kind: 'header' | 'footer', partName: string): CheckFailure | undefined => {
        if (!pkg.has(partName)) return undefined;
        const txt = hfVisibleTextWithoutPageFields(pkg.xml(partName));
        const toks = tokenize(txt);
        const pool = kind === 'header' ? domHeaderTokens : domFooterTokens;
        const missing = toks.filter((t) => !pool.has(t));
        if (missing.length > 0 && toks.length > 0) {
          return {
            message: `A running ${kind} on screen is missing words from the Word file.`,
            where: kind,
            expected: toks.slice(0, 8).join(' '),
            found: `missing: ${missing.slice(0, 8).join(' ')}`,
          };
        }
        return undefined;
      };
      if (input.pages.length > 0) {
        let lastTitlePg = false;
        for (const s of sectEls) {
          const titlePgEl = child(s, W, 'titlePg');
          const tpVal = titlePgEl ? (attribute(titlePgEl, W, 'val') ?? '1') : '0';
          lastTitlePg = titlePgEl !== undefined && tpVal !== '0' && tpVal !== 'false';
          for (const ref of s.children) {
            if (!is(ref, W, 'headerReference') && !is(ref, W, 'footerReference')) continue;
            const ty = attribute(ref, W, 'type') ?? 'default';
            if (ty !== 'default' && ty !== 'first') continue;
            const rid = [...ref.attributes].find(([k]) => k.startsWith(`${NS.r}|`))?.[1];
            const target = rid ? relMap.get(rid) : undefined;
            if (!target) continue;
            const kind = ref.name === 'headerReference' ? 'header' : 'footer';
            if (ty === 'default') inForceDef.set(kind, target);
            else inForceFirst.set(kind, target);
          }
        }
        const required = new Map<'header' | 'footer', string>();
        for (const kind of ['header', 'footer'] as const) {
          if (lastTitlePg) {
            const firstPart = inForceFirst.get(kind);
            if (firstPart) required.set(kind, firstPart);
            else if (sectEls.length === 1 && input.pages.length > 1 && inForceDef.has(kind)) {
              required.set(kind, inForceDef.get(kind)!);
            }
          } else {
            const defPart = inForceDef.get(kind);
            if (defPart) required.set(kind, defPart);
          }
        }
        for (const [kind, part] of required) {
          const hfFail = checkHfTokenSet(kind, part);
          if (hfFail) {
            failure = hfFail;
            break;
          }
        }
      }
    }

    if (!failure) {
      note = `${expBody.length} main words/figures, ${expectedNumbers.length} clause numbers, ${expFn.length} footnote words, and ${expEn.length} endnote words matched across ${input.pages.length} page${input.pages.length === 1 ? '' : 's'}.`;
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
