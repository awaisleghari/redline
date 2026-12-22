/**
 * Pure adapters projecting Redline's checked comparison outputs into
 * the unified `LegalInsightsDoc` model:
 *   - `fromPdfCompareOutput(diff, opts)` for PDF↔PDF and Word↔PDF
 *   - `fromStaticRedlineDocx(bytes, opts)` for checked static Word redlines
 */
import { DOMParser } from '@xmldom/xmldom';
import { NS } from '../../common/namespaces';
import { unzip } from '../../common/zip';
import { COVER_STYLE } from '../cover-page';
import { isWord, kid, kids, NumberCounter, shownText, StyleSheet } from '../original-reader';
import type { DiffHunk, PdfCompareOutput, RenderedRedlineBlock } from '../pdf-protocol';
import { CHANGE_STYLE, DELETED_COLOR, INSERTED_COLOR, OLD_NUMBER_STYLE, PARAGRAPH_SIGN_STYLE } from '../static-redline';
import type { IntelBlock, IntelBlockKind, IntelOp, IntelSpan, LegalInsightsDoc, WordFieldRef } from './types';

const W = NS.w;
const decoder = new TextDecoder();

const COVER_STYLES = new Set<string>(Object.values(COVER_STYLE));

export interface PdfAdapterOptions {
  meta?: LegalInsightsDoc['meta'];
  /** Optional map of flowing viewer `stopId` -> 1-based flowing page number. */
  stopPageMap?: Map<number, number>;
  /** Optional Word field audit entries (when modified upload is `.docx`). */
  wordFieldRefs?: WordFieldRef[];
}

function sourcePageOfHunk(h: DiffHunk, fallback: number): number {
  return h.mod_boxes[0]?.page ?? h.orig_boxes[0]?.page ?? fallback;
}

function needsPdfLeadingSpace(
  prevText: string,
  nextText: string,
  prevEndsOpenQuote: boolean,
  nextStartsCloseQuote: boolean,
): boolean {
  if (!prevText || !nextText) return false;
  if (prevEndsOpenQuote || nextStartsCloseQuote) return false;
  const last = prevText[prevText.length - 1]!;
  const first = nextText[0]!;
  if (/\s/.test(last) || /\s/.test(first)) return false;
  if (/^[,.;:!?%)\]}\u201D\u2019]/.test(first)) return false;
  // "$" and "75,000" are read from a PDF as two words, but they are one amount.
  if (/[([{\u201C'\u2018$\u20AC\u00A3\u00A5\u20B9]$/.test(last)) return false;
  return true;
}

/**
 * Convert a `PdfCompareOutput` into `LegalInsightsDoc`, assigning sequential
 * `stopId`s 1-for-1 with `src/app/pdf-flowing-view.ts`.
 */
export function fromPdfCompareOutput(
  diff: PdfCompareOutput,
  opts: PdfAdapterOptions = {},
): LegalInsightsDoc {
  const blocks: IntelBlock[] = [];
  let stopCounter = 0;
  let lastPage = 1;

  const convertHunks = (hunks: DiffHunk[]): { spans: IntelSpan[]; page: number; mappedPage?: number } => {
    const spans: IntelSpan[] = [];
    let blockPage: number | undefined;
    let firstMappedPage: number | undefined;
    let prevOrigText = '';
    let prevModText = '';
    let inOrigQuote = false;
    let inModQuote = false;

    for (const h of hunks) {
      if (!h.text) continue;
      if (h.op === 'equal') {
        const pg = sourcePageOfHunk(h, lastPage);
        blockPage ??= pg;
        lastPage = pg;
        const needOrig = needsPdfLeadingSpace(prevOrigText, h.text, inOrigQuote && prevOrigText.endsWith('"'), inOrigQuote && h.text.startsWith('"'));
        const needMod = needsPdfLeadingSpace(prevModText, h.text, inModQuote && prevModText.endsWith('"'), inModQuote && h.text.startsWith('"'));
        const prefix = needOrig || needMod ? ' ' : '';
        spans.push({ op: 'equal', text: `${prefix}${h.text}`, page: pg });
        prevOrigText = h.text;
        prevModText = h.text;
        if (((h.text.match(/"/g) ?? []).length % 2) === 1) {
          inOrigQuote = !inOrigQuote;
          inModQuote = !inModQuote;
        }
      } else {
        const stopId = ++stopCounter;
        const mappedPage = opts.stopPageMap?.get(stopId);
        if (mappedPage !== undefined) firstMappedPage ??= mappedPage;
        const pg = mappedPage ?? sourcePageOfHunk(h, lastPage);
        blockPage ??= pg;
        lastPage = pg;
        const isOrigSide = h.op === 'delete' || h.op === 'move_from';
        const prevText = isOrigSide ? prevOrigText : prevModText;
        const inQ = isOrigSide ? inOrigQuote : inModQuote;
        const prefix = needsPdfLeadingSpace(prevText, h.text, inQ && prevText.endsWith('"'), inQ && h.text.startsWith('"')) ? ' ' : '';
        spans.push({ op: h.op, text: `${prefix}${h.text}`, stopId, page: pg });
        if (isOrigSide) {
          prevOrigText = h.text;
          if (((h.text.match(/"/g) ?? []).length % 2) === 1) inOrigQuote = !inOrigQuote;
        } else {
          prevModText = h.text;
          if (((h.text.match(/"/g) ?? []).length % 2) === 1) inModQuote = !inModQuote;
        }
      }
    }
    return { spans, page: firstMappedPage ?? blockPage ?? lastPage, mappedPage: firstMappedPage };
  };

  const pushBlock = (b: RenderedRedlineBlock, isFootnote: boolean): void => {
    const sourceBlock = `${isFootnote ? 'footnote' : 'body'}-${b.id}`;
    const kind: IntelBlockKind = isFootnote
      ? 'footnote'
      : b.kind === 'Heading'
        ? 'heading'
        : b.kind === 'TableRow'
          ? 'table_row'
          : 'paragraph';

    if (b.kind === 'TableRow' && b.cells && b.cells.length > 0) {
      const spans: IntelSpan[] = [];
      let rowPage: number | undefined;
      let rowMappedPage: number | undefined;
      for (let ci = 0; ci < b.cells.length; ci++) {
        if (ci > 0 && spans.length > 0) {
          spans.push({ op: 'equal', text: ' | ', page: rowPage ?? lastPage });
        }
        const cellRes = convertHunks(b.cells[ci]!);
        rowPage ??= cellRes.page;
        if (cellRes.mappedPage !== undefined) rowMappedPage ??= cellRes.mappedPage;
        spans.push(...cellRes.spans);
      }
      if (spans.length > 0) {
        blocks.push({ index: blocks.length, kind, page: rowMappedPage ?? rowPage ?? lastPage, spans, sourceBlock });
      }
      return;
    }

    const res = convertHunks(b.hunks);
    if (res.spans.length > 0) {
      blocks.push({ index: blocks.length, kind, page: res.mappedPage ?? res.page, spans: res.spans, sourceBlock });
    }
  };

  for (const b of diff.body_blocks) pushBlock(b, false);
  for (const b of diff.footnote_blocks) pushBlock(b, true);

  return {
    blocks,
    wordFieldRefs: opts.wordFieldRefs,
    meta: opts.meta,
  };
}

export interface StaticDocxAdapterOptions {
  meta?: LegalInsightsDoc['meta'];
  wordFieldRefs?: WordFieldRef[];
}

function findPart(files: Map<string, Uint8Array>, wanted: string): string | undefined {
  if (files.has(wanted)) return wanted;
  const lower = wanted.toLowerCase();
  for (const name of files.keys()) {
    if (name.toLowerCase() === lower) return name;
  }
  return undefined;
}

function readHeadingStyleIds(stylesXml: string | undefined): Set<string> {
  const out = new Set<string>();
  if (!stylesXml) return out;
  const root = new DOMParser().parseFromString(stylesXml, 'application/xml').documentElement as unknown as Element;
  if (!root) return out;
  for (const s of kids(root)) {
    if (!isWord(s, 'style')) continue;
    const id = s.getAttributeNS(W, 'styleId') ?? s.getAttribute('w:styleId') ?? '';
    if (!id) continue;
    const nameVal = kid(s, 'name')?.getAttributeNS(W, 'val') ?? '';
    const outlineLvl = kid(kid(s, 'pPr'), 'outlineLvl')?.getAttributeNS(W, 'val') ?? '';
    if (/^heading\s*[1-9]$/i.test(nameVal.trim()) || /^heading\s*[1-9]$/i.test(id.trim())) {
      out.add(id);
    } else if (/^[0-5]$/.test(outlineLvl)) {
      out.add(id);
    }
  }
  return out;
}

function detectStaticColors(body: Element, styles: StyleSheet): { inserted: string; deleted: string } {
  const colors = new Set<string>();
  const paragraphs = body.getElementsByTagNameNS(W, 'p');
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs.item(i) as Element;
    const pStyle = kid(kid(p, 'pPr'), 'pStyle')?.getAttributeNS(W, 'val') ?? '';
    if (!COVER_STYLES.has(pStyle)) continue;
    const runs = p.getElementsByTagNameNS(W, 'r');
    for (let ri = 0; ri < runs.length; ri++) {
      const look = styles.effectiveLook(kid(runs.item(ri) as Element, 'rPr'), p);
      if (look.color) colors.add(look.color.toUpperCase());
    }
  }
  const inserted =
    colors.has(INSERTED_COLOR.alternative) && !colors.has(INSERTED_COLOR.standard)
      ? INSERTED_COLOR.alternative
      : INSERTED_COLOR.standard;
  const deleted =
    colors.has(DELETED_COLOR.alternative) && !colors.has(DELETED_COLOR.standard)
      ? DELETED_COLOR.alternative
      : DELETED_COLOR.standard;
  return { inserted, deleted };
}

function opForRunLook(
  look: { color?: string; strike: boolean; doubleUnderline: boolean },
  rPr: Element | undefined,
  colors: { inserted: string; deleted: string },
): IntelOp {
  const color = look.color?.toUpperCase();
  const hasDStrike = !!kid(rPr, 'dstrike') && !['0', 'false', 'off'].includes(kid(rPr, 'dstrike')?.getAttributeNS(W, 'val') ?? '1');
  if (color === CHANGE_STYLE.movedFrom.color && hasDStrike) return 'move_from';
  if (color === CHANGE_STYLE.movedTo.color && look.doubleUnderline) return 'move_to';
  if (color === colors.deleted && look.strike && !hasDStrike) return 'delete';
  if (color === colors.inserted && look.doubleUnderline) return 'insert';
  return 'equal';
}

function mergeAdjacentSpans(raw: IntelSpan[]): IntelSpan[] {
  const out: IntelSpan[] = [];
  for (const s of raw) {
    if (!s.text) continue;
    const prev = out[out.length - 1];
    if (prev && prev.op === s.op && !!prev.isOldNumber === !!s.isOldNumber) {
      prev.text += s.text;
    } else {
      out.push({ ...s });
    }
  }
  return out;
}

/**
 * Parse a checked static redline `.docx` (produced by `makeStaticRedline`)
 * directly into `LegalInsightsDoc` for headless analysis, testing, and PR 2 exports.
 */
export async function fromStaticRedlineDocx(
  staticRedlineBytes: Uint8Array,
  opts: StaticDocxAdapterOptions = {},
): Promise<LegalInsightsDoc> {
  const files = await unzip(staticRedlineBytes);
  const docPath = findPart(files, 'word/document.xml');
  if (!docPath) {
    throw new Error('Invalid static redline DOCX: missing word/document.xml');
  }
  const stylesPath = findPart(files, 'word/styles.xml');
  const numberingPath = findPart(files, 'word/numbering.xml');
  const footnotesPath = findPart(files, 'word/footnotes.xml');

  const parser = new DOMParser();
  const docRoot = parser.parseFromString(decoder.decode(files.get(docPath)!), 'application/xml').documentElement as unknown as Element;
  const body = kid(docRoot, 'body');
  if (!body) {
    throw new Error('Invalid static redline DOCX: missing w:body');
  }
  const stylesXml = stylesPath ? decoder.decode(files.get(stylesPath)!) : undefined;
  const numberingXml = numberingPath ? decoder.decode(files.get(numberingPath)!) : undefined;

  const styles = new StyleSheet(stylesXml);
  const headingStyles = readHeadingStyleIds(stylesXml);
  const counter = new NumberCounter(numberingXml);
  const colors = detectStaticColors(body, styles);

  const blocks: IntelBlock[] = [];
  let page = 1;
  let stopCounter = 0;

  const extractParagraphSpans = (p: Element): { spans: IntelSpan[]; isHeading: boolean } => {
    const pPr = kid(p, 'pPr');
    const pStyle = kid(pPr, 'pStyle')?.getAttributeNS(W, 'val') ?? '';
    if (COVER_STYLES.has(pStyle)) return { spans: [], isHeading: false };

    const isHeading =
      headingStyles.has(pStyle) ||
      /^heading\s*[1-9]$/i.test(pStyle) ||
      /^[0-5]$/.test(kid(pPr, 'outlineLvl')?.getAttributeNS(W, 'val') ?? '');

    const raw: IntelSpan[] = [];
    const numLabel = counter.label(styles.numPr(p));
    if (numLabel) {
      raw.push({ op: 'equal', text: `${numLabel} `, page });
    }

    const walkRuns = (el: Element): void => {
      for (const c of kids(el)) {
        if (isWord(c, 'pPr') || isWord(c, 'p') || isWord(c, 'tbl')) continue;
        if (isWord(c, 'r')) {
          const rPr = kid(c, 'rPr');
          const rStyle = kid(rPr, 'rStyle')?.getAttributeNS(W, 'val') ?? '';
          // Skip synthetic paragraph-break notes (`¶ break added`, `¶ table row removed`).
          if (rStyle === PARAGRAPH_SIGN_STYLE) continue;
          const isOldNumber = rStyle === OLD_NUMBER_STYLE;
          const look = styles.effectiveLook(rPr, p);
          if (look.hidden) continue;
          const op: IntelOp = isOldNumber ? 'delete' : opForRunLook(look, rPr, colors);

          let text = '';
          for (const rc of kids(c)) {
            if (!isWord(rc)) continue;
            const rcName = rc.localName;
            if (rcName === 't') text += shownText(rc);
            else if (rcName === 'tab' || rcName === 'br' || rcName === 'cr') {
              if (rcName === 'br' && rc.getAttributeNS(W, 'type') === 'page') {
                page += 1;
              }
              text += ' ';
            } else if (rcName === 'lastRenderedPageBreak') {
              page += 1;
            } else if (rcName === 'noBreakHyphen') {
              text += '-';
            }
          }
          if (text) {
            raw.push({ op, text, page, isOldNumber: isOldNumber || undefined });
          }
        } else if (isWord(c, 'sdt')) {
          const content = kid(c, 'sdtContent');
          if (content) walkRuns(content);
        } else if (isWord(c, 'hyperlink') || isWord(c, 'smartTag') || isWord(c, 'customXml')) {
          walkRuns(c);
        }
      }
    };

    walkRuns(p);

    const merged = mergeAdjacentSpans(raw);
    for (const s of merged) {
      if (s.op !== 'equal' && !s.isOldNumber) {
        s.stopId = ++stopCounter;
      }
    }
    return { spans: merged, isHeading };
  };

  const walkContainer = (container: Element, isFootnote: boolean): void => {
    for (const c of kids(container)) {
      if (isWord(c, 'p')) {
        const pPr = kid(c, 'pPr');
        const pStyle = kid(pPr, 'pStyle')?.getAttributeNS(W, 'val') ?? '';
        if (COVER_STYLES.has(pStyle)) {
          continue;
        }
        const { spans, isHeading } = extractParagraphSpans(c);
        if (spans.some((s) => s.text.trim().length > 0)) {
          blocks.push({
            index: blocks.length,
            kind: isFootnote ? 'footnote' : isHeading ? 'heading' : 'paragraph',
            page,
            spans,
          });
        }
      } else if (isWord(c, 'tbl')) {
        for (const tr of kids(c)) {
          if (!isWord(tr, 'tr')) continue;
          const rowSpans: IntelSpan[] = [];
          let cellIdx = 0;
          for (const tc of kids(tr)) {
            if (!isWord(tc, 'tc')) continue;
            if (cellIdx > 0 && rowSpans.length > 0) {
              rowSpans.push({ op: 'equal', text: ' | ', page });
            }
            for (const p of kids(tc)) {
              if (!isWord(p, 'p')) continue;
              const { spans } = extractParagraphSpans(p);
              rowSpans.push(...spans);
            }
            cellIdx += 1;
          }
          if (rowSpans.some((s) => s.text.trim().length > 0)) {
            blocks.push({
              index: blocks.length,
              kind: isFootnote ? 'footnote' : 'table_row',
              page,
              spans: rowSpans,
            });
          }
        }
      }
    }
  };

  walkContainer(body, false);

  if (footnotesPath) {
    const fnRoot = parser.parseFromString(decoder.decode(files.get(footnotesPath)!), 'application/xml').documentElement as unknown as Element;
    if (fnRoot) {
      for (const fn of kids(fnRoot)) {
        if (!isWord(fn, 'footnote')) continue;
        const type = fn.getAttributeNS(W, 'type');
        if (type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice') continue;
        const id = fn.getAttributeNS(W, 'id') ?? '';
        if (id === '-1' || id === '0') continue;
        walkContainer(fn, true);
      }
    }
  }

  return {
    blocks,
    wordFieldRefs: opts.wordFieldRefs,
    meta: opts.meta,
  };
}
