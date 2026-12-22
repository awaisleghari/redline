/**
 * Shared text-projection, heading/clause context annotation, and snippet
 * helpers for Legal Insights analyzers.
 */
import type { IntelBlock, IntelOp, IntelSpan } from './types';

export interface SpanRange {
  start: number;
  end: number;
  span: IntelSpan;
  op: IntelOp;
  stopId?: number;
}

export interface BlockProjection {
  originalText: string;
  modifiedText: string;
  origSpanRanges: SpanRange[];
  modSpanRanges: SpanRange[];
  hasChange: boolean;
}

/** Normalize typography artifacts (NBSP, thin/narrow spaces, smart quotes, dashes). */
export function normalizeLegalText(input: string): string {
  return input
    .replace(/\u00AD|\u200B|\u200C|\u200D|\uFEFF/g, '')
    .replace(/[\u00A0\u2002\u2003\u2007\u2009\u202F]/g, ' ')
    .replace(/[\u2018\u2019\u201B\u2032]/g, "'")
    .replace(/[\u201C\u201D\u201F\u2033]/g, '"')
    .replace(/[\u2013\u2014\u2212]/g, '-');
}

/** Collapse whitespace runs and trim; used for normalized equality checks and snippets. */
export function squashWhitespace(input: string): string {
  return normalizeLegalText(input).replace(/\s+/g, ' ').trim();
}

/** Normalize a value string for "did this figure actually change?" comparison. */
export function normalizeCompareValue(input: string): string {
  return squashWhitespace(input).toLowerCase();
}

function appendSpan(
  target: { text: string; ranges: SpanRange[] },
  span: IntelSpan,
  cleaned: string,
): void {
  if (!cleaned) return;
  const start = target.text.length;
  target.text += cleaned;
  target.ranges.push({
    start,
    end: target.text.length,
    span,
    op: span.op,
    stopId: span.stopId,
  });
}

/**
 * Project an `IntelBlock` into its clean `originalText` (equal + delete + move_from + old numbers)
 * and `modifiedText` (equal + insert + move_to), preserving character-range mappings back to spans.
 */
export function projectBlockText(block: IntelBlock): BlockProjection {
  const orig = { text: '', ranges: [] as SpanRange[] };
  const mod = { text: '', ranges: [] as SpanRange[] };
  let hasChange = false;

  for (const span of block.spans) {
    const cleaned = normalizeLegalText(span.text);
    if (!cleaned) continue;

    if (span.isOldNumber) {
      appendSpan(orig, span, cleaned);
      continue;
    }

    if (span.op !== 'equal') hasChange = true;

    if (span.op === 'equal') {
      appendSpan(orig, span, cleaned);
      appendSpan(mod, span, cleaned);
    } else if (span.op === 'delete' || span.op === 'move_from') {
      appendSpan(orig, span, cleaned);
    } else if (span.op === 'insert' || span.op === 'move_to') {
      appendSpan(mod, span, cleaned);
    }
  }

  return {
    originalText: orig.text,
    modifiedText: mod.text,
    origSpanRanges: orig.ranges,
    modSpanRanges: mod.ranges,
    hasChange,
  };
}

/** First non-equal `stopId` overlapping `[start, end)`, or undefined. */
export function firstChangedStopInRange(
  ranges: SpanRange[],
  start: number,
  end: number,
): number | undefined {
  for (const r of ranges) {
    if (r.end <= start) continue;
    if (r.start >= end) break;
    if (r.op !== 'equal' && r.stopId !== undefined) return r.stopId;
  }
  return undefined;
}

/** True when `[start, end)` overlaps at least one non-equal span. */
export function overlapsChangedSpan(
  ranges: SpanRange[],
  start: number,
  end: number,
): boolean {
  for (const r of ranges) {
    if (r.end <= start) continue;
    if (r.start >= end) break;
    if (r.op !== 'equal') return true;
  }
  return false;
}

/** First non-equal `stopId` anywhere in a block's spans. */
export function firstBlockChangeStop(block: IntelBlock): number | undefined {
  for (const s of block.spans) {
    if (s.op !== 'equal' && s.stopId !== undefined) return s.stopId;
  }
  return undefined;
}

/** Return a single-line trimmed context snippet centered around `[matchStart, matchEnd)`. */
export function buildContextSnippet(
  text: string,
  matchStart: number,
  matchEnd: number,
  maxLen = 140,
): string {
  // Collapse whitespace while tracking the mapped range in `flat`.
  let flat = '';
  let mappedStart = 0;
  let mappedEnd = 0;
  let inSpace = false;
  for (let i = 0; i < text.length; i++) {
    if (i === matchStart) mappedStart = flat.length;
    if (i === matchEnd) mappedEnd = flat.length;
    const ch = text[i]!;
    if (/\s/.test(ch)) {
      if (!inSpace && flat.length > 0) {
        flat += ' ';
        inSpace = true;
      }
    } else {
      flat += ch;
      inSpace = false;
    }
  }
  if (matchStart >= text.length) mappedStart = flat.length;
  if (matchEnd >= text.length) mappedEnd = flat.length;
  flat = flat.trimEnd();
  if (!flat) return '';
  if (flat.length <= maxLen) return flat;

  const safeStart = Math.max(0, Math.min(mappedStart, flat.length));
  const safeEnd = Math.max(safeStart, Math.min(mappedEnd, flat.length));
  const matchLen = safeEnd - safeStart;
  const budget = Math.max(20, maxLen - matchLen);
  const leftPad = Math.floor(budget / 2);
  let sliceStart = Math.max(0, safeStart - leftPad);
  let sliceEnd = Math.min(flat.length, sliceStart + maxLen);
  if (sliceEnd === flat.length) {
    sliceStart = Math.max(0, sliceEnd - maxLen);
  }

  // Snap outward/inward to word boundaries where convenient.
  if (sliceStart > 0) {
    const nextSpace = flat.indexOf(' ', sliceStart);
    if (nextSpace !== -1 && nextSpace < safeStart && nextSpace - sliceStart < 18) {
      sliceStart = nextSpace + 1;
    }
  }
  if (sliceEnd < flat.length) {
    const prevSpace = flat.lastIndexOf(' ', sliceEnd);
    if (prevSpace > safeEnd && sliceEnd - prevSpace < 18) {
      sliceEnd = prevSpace;
    }
  }

  const prefix = sliceStart > 0 ? '…' : '';
  const suffix = sliceEnd < flat.length ? '…' : '';
  return `${prefix}${flat.slice(sliceStart, sliceEnd).trim()}${suffix}`;
}

/** Detect TOC dot-leader lines (`Schedule B .......... 15`) so they aren't treated as headings/targets. */
export function isTocLeaderLine(text: string): boolean {
  const t = text.trim();
  return /\.{4,}\s*\d+\s*$/.test(t) || /(?:\s\.\s){3,}\s*\d+\s*$/.test(t);
}

const LEADING_KEYWORD_RE =
  /^\s*((?:Article|ARTICLE|Section|SECTION|Clause|CLAUSE|Schedule|SCHEDULE|Exhibit|EXHIBIT|Annex|ANNEX|Annexe|ANNEXE|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(?:\d+(?:\.\d+)*|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\s*[(][a-zA-Z0-9]+[)])?)(?:\s*[:.\-\u2013\u2014]?\s*(.*))?$/;

const LEADING_NUMERIC_CLAUSE_RE =
  /^\s*(\d+[A-Z]?(?:\.\d+[A-Z]?){1,4})\.?(?:\s+([A-Z\u00C0-\u00DE][^\n]{0,80})|\s*)$/;

const LEADING_SIMPLE_NUM_HEADING_RE =
  /^\s*(\d{1,3}[A-Z]?)\.\s+([A-Z\u00C0-\u00DE[][A-Za-z\u00C0-\u00FF0-9&,'"\s/()[\]-]{1,65})$/;

const LEADING_FOOTNOTE_NUM_RE = /^\s*(\d{1,3})(?:\s|\.|\)|:)/;

function cleanHeadingTitle(raw: string): string {
  const single = squashWhitespace(raw);
  if (single.length <= 72) return single;
  const cut = single.slice(0, 72);
  const space = cut.lastIndexOf(' ');
  return `${(space > 24 ? cut.slice(0, space) : cut).trim()}…`;
}

function joinHeading(label: string, rest: string): string {
  const a = cleanHeadingTitle(label);
  const b = cleanHeadingTitle(rest);
  const combined = `${a} — ${b}`;
  if (combined.length <= 76) return combined;
  const cut = combined.slice(0, 76);
  const space = cut.lastIndexOf(' ');
  return `${(space > 24 ? cut.slice(0, space) : cut).trim()}…`;
}

/**
 * The number a paragraph begins with: "4.2 Interest", "6. Term", "(1.5) Notices", "2A. Data", "3. [Not used]". Many
 * contracts number their clauses without Word's heading styles, and a PDF has no styles at all.
 */
export function leadingNumberOf(text: string): string | undefined {
  const m = /^\s*(\(?)(\d{1,3}[A-Z]{0,2}(?:\.\d{1,3}[A-Z]?){0,4})([.)]{0,2})(?=\s+(\S)|\s*$)/.exec(text);
  if (!m) return undefined;
  // "45 days" begins with a number too: without a dot or bracket after it, the words must begin like a title.
  const marked = !!m[3] || m[2]!.includes('.');
  if (!marked && (!m[4] || !/["[(A-Z\u00C0-\u00DE]/.test(m[4]) || MONTH_RE.test(text.trim().slice(m[2]!.length).trim()))) return undefined;
  return m[2];
}
const MONTH_RE = /^(?:January|February|March|April|May|June|July|August|September|October|November|December)\b/;

/** "6. Term" or "6. TERM AND TERMINATION": a number and a short title, standing alone in its paragraph. */
export function isNumberedTitle(text: string): boolean {
  return LEADING_SIMPLE_NUM_HEADING_RE.test(text.trim());
}

/**
 * The words of each paragraph in one version. Where clause 6 went and clause 7 became 6, the redline can hold the new
 * heading in two paragraphs: "6. [Indemnity]" and "[7.] Term". The number is put back with its title.
 */
export function versionTexts(projections: readonly BlockProjection[], side: 'orig' | 'mod'): string[] {
  const texts = projections.map((one) => (side === 'orig' ? one.originalText : one.modifiedText));
  return texts.map((text, i) => {
    if (!/^\s*\d{1,3}(?:\.\d{1,3})*\.?\s*$/.test(text)) return text;
    const title = texts.slice(i + 1, i + 40).find((next) => next.trim()) ?? '';
    return isNumberedTitle(`${text.trim().replace(/\.$/, '')}. ${title.trim()}`) ? `${text.trim()} ${title.trim()}` : text;
  });
}

function extractClauseStarterLabel(text: string, isHeading: boolean): string | undefined {
  const trimmed = squashWhitespace(text);
  if (!trimmed || isTocLeaderLine(trimmed)) return undefined;

  const kw = LEADING_KEYWORD_RE.exec(trimmed);
  if (kw) {
    const label = kw[1]!.replace(/\s+/g, ' ').trim();
    const rest = (kw[2] ?? '').trim();
    // Require either heading style, punctuation after the label, or capitalized title text
    // so mid-sentence prose starting with "Section 5 applies..." isn't mistaken for a heading.
    if (
      isHeading ||
      rest === '' ||
      /^\s*(?:Article|ARTICLE|Section|SECTION|Clause|CLAUSE|Schedule|SCHEDULE|Exhibit|EXHIBIT|Annex|ANNEX|Annexe|ANNEXE|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(?:\d+|[IVXLCDM]+|[A-Z](?:-\d+)?)\s*[:.\-\u2013\u2014]/.test(trimmed) ||
      /^(?:[A-Z\u00C0-\u00DE][^\n]{0,48})$/.test(rest)
    ) {
      if (isHeading && rest && rest.length <= 50 && !/[.;]$/.test(rest)) {
        return joinHeading(label, rest);
      }
      return label;
    }
  }

  const dec = LEADING_NUMERIC_CLAUSE_RE.exec(trimmed);
  if (dec) {
    const num = dec[1]!;
    if (isHeading && dec[2] && dec[2].length <= 50 && !/[.;]$/.test(dec[2].trim())) {
      return joinHeading(`Section ${num}`, dec[2]);
    }
    return `Section ${num}`;
  }

  if (isHeading) {
    const simple = LEADING_SIMPLE_NUM_HEADING_RE.exec(trimmed);
    if (simple) {
      return joinHeading(`Section ${simple[1]}`, simple[2]!);
    }
    if (trimmed.length <= 80 && !/[;]$/.test(trimmed)) {
      return cleanHeadingTitle(trimmed);
    }
  }

  return undefined;
}

/** A paragraph that may open a top-level clause: its number, and how much it looks like the start of one. */
interface Opening {
  at: number;
  top: number;
  weight: number;
}

/**
 * Which paragraphs open a clause, in a contract whose clauses are numbered but not styled as headings.
 *
 * Seen alone, "2. Support" may be clause 2 or the second item of a list, and nothing in it tells which. So the whole
 * document is read at once: of all rising runs of numbers, the one that looks most like clauses is taken. A styled
 * heading or a "4.2" counts for most, then a short title with words below it, then any other numbered paragraph.
 */
function clauseOpenings(texts: readonly string[], blocks: readonly IntelBlock[]): Set<number> {
  const chosen = new Set<number>();
  const simple = (text: string | undefined): number => Number(/^\s*(\d{1,3})(?:[.)]\s|\s+[A-Z\u00C0-\u00DE])/.exec(text ?? '')?.[1] ?? NaN);
  const part = (openings: Opening[]): void => {
    // The best run that ends with each number so far.
    const best = new Map<number, { score: number; run: Opening; before?: { run: Opening; before?: unknown } }>();
    for (const one of openings) {
      let last: { score: number; run: Opening; before?: unknown } | undefined;
      let score = 0;
      for (const [top, run] of best) {
        if (top > one.top || (top === one.top && one.weight < 4)) continue;
        const missing = Math.min(3, Math.max(0, one.top - top - 1));
        if (run.score - missing * 0.5 > score) {
          score = run.score - missing * 0.5;
          last = run;
        }
      }
      const total = score + one.weight;
      if (total > (best.get(one.top)?.score ?? 0)) best.set(one.top, { score: total, run: one, before: last as never });
    }
    let end = [...best.values()].sort((a, b) => b.score - a.score)[0] as { run: Opening; before?: unknown } | undefined;
    const run = new Set<Opening>();
    while (end) {
      run.add(end.run);
      end = end.before as { run: Opening; before?: unknown } | undefined;
    }
    // The items that follow on a list are of that list, though the last clause has a lower number than they do.
    let previous: Opening | undefined;
    for (const one of openings) {
      if (run.has(one) && one.weight < 4 && previous && previous.top === one.top - 1 && !run.has(previous) && previous.weight < 4) run.delete(one);
      previous = one;
    }
    for (const one of run) chosen.add(one.at);
  };

  let openings: Opening[] = [];
  texts.forEach((raw, at) => {
    const block = blocks[at]!;
    if (block.kind === 'footnote' || block.kind === 'running' || block.kind === 'table_row') return;
    const text = squashWhitespace(raw);
    if (!text || isTocLeaderLine(text)) return;
    // Each schedule numbers its paragraphs from 1 again.
    if (/^(?:Schedule|SCHEDULE|Exhibit|EXHIBIT|Annexe?|ANNEXE?|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+[\dA-Z]+(?:\s*[-:.(\u2013\u2014]|$)/.test(text)) {
      part(openings);
      openings = [];
      return;
    }
    const number = leadingNumberOf(text);
    // "(1) ACME LIMITED" names a party or an item. Clauses are not numbered so.
    if (!number || /^\(\d+[A-Z]*\)/.test(text)) return;
    const top = parseInt(number, 10);
    if (/[.A-Z]/.test(number)) return void openings.push({ at, top, weight: 4 });
    if (block.kind === 'heading') return void openings.push({ at, top, weight: 5 });
    const below = texts.slice(at + 1, at + 8).find((next, n) => next.trim() && blocks[at + 1 + n]!.kind !== 'running');
    const title = isNumberedTitle(text) && below !== undefined && simple(below) !== top + 1;
    openings.push({ at, top, weight: title ? 3 : 1 });
  });
  part(openings);
  return chosen;
}

/**
 * Annotate every block with a human-readable `clauseLabel`.
 */
export function annotateClauseLabels(blocks: IntelBlock[]): IntelBlock[] {
  const projections = blocks.map(projectBlockText);
  const startersOf = (side: 'orig' | 'mod'): (string | undefined)[] => {
    const texts = versionTexts(projections, side);
    const opens = clauseOpenings(texts, blocks);
    return texts.map((text, i) => {
      const isHeading = blocks[i]!.kind === 'heading';
      if (!text.trim()) return undefined;
      const label = extractClauseStarterLabel(text, isHeading || (opens.has(i) && isNumberedTitle(text)));
      if (label) return label;
      const number = leadingNumberOf(squashWhitespace(text));
      return number && (opens.has(i) || number.includes('.')) ? `Section ${number}` : undefined;
    });
  };
  const original = startersOf('orig');
  const modified = startersOf('mod');
  let active = 'Preamble';
  // The clause that went, for the paragraphs that went with it.
  let gone: string | undefined;

  return blocks.map((block, i) => {
    const proj = projections[i]!;
    const modTrim = proj.modifiedText.trim();
    if (block.kind === 'footnote') {
      const m = LEADING_FOOTNOTE_NUM_RE.exec(modTrim || proj.originalText.trim());
      return { ...block, clauseLabel: m ? `Footnote ${m[1]}` : 'Footnotes' };
    }
    if (block.kind === 'running') return { ...block, clauseLabel: 'Header or footer' };
    if (!modTrim && proj.originalText.trim()) {
      gone = original[i] ?? gone;
      return { ...block, clauseLabel: gone ?? active };
    }
    if (modified[i]) {
      active = modified[i];
      gone = undefined;
    }
    return { ...block, clauseLabel: active };
  });
}

/** Safe RegExp escaper. */
export function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
