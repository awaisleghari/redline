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
      appendSpan(orig, span, span.originalText === undefined ? cleaned : normalizeLegalText(span.originalText));
      continue;
    }

    if (span.op !== 'equal') hasChange = true;

    if (span.op === 'equal') {
      appendSpan(orig, span, span.originalText === undefined ? cleaned : normalizeLegalText(span.originalText));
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

/** A numbered paragraph: the clause it may open, and how sure that is. */
interface Opening {
  at: number;
  top: number;
  /** 3: a styled heading or a "4.2". 2: a short title with words below it. 1: any other numbered paragraph. */
  sure: 1 | 2 | 3;
  title: string;
  /** "6 Term": no dot after the number. An address ("12 High Street") looks the same. */
  dotless: boolean;
  /** The numbered paragraph before it is an item of a list, and this has the next number. */
  afterItem: boolean;
}

/**
 * Which numbered paragraphs open a clause, when the clauses are not styled as headings. Seen alone, "2. Support" may be
 * clause 2 or the second item of a list. What tells them apart is the order of the numbers: a list begins again at 1
 * inside a clause, and after it the clauses go on where they were.
 */
function openClauses(openings: readonly Opening[], chosen: Set<number>, contents: Set<number>): void {
  let taken: Opening[] = [];
  let last = 0;
  const take = (one: Opening): void => {
    chosen.add(one.at);
    taken.push(one);
    last = one.top;
  };
  for (let i = 0; i < openings.length; i++) {
    const one = openings[i]!;
    // The same first title twice: what came before were the contents, and this is the real clause 1.
    if (one.top === 1 && one.title && taken.some((earlier) => earlier.top === 1 && earlier.title === one.title)) {
      for (const earlier of openings.slice(0, i)) contents.add(earlier.at);
      taken = [];
      take(one);
      continue;
    }
    if (one.sure === 3) {
      take(one);
      continue;
    }
    if (one.top === 1 && last >= 1) {
      // The numbers begin again. The run from here: 1, 2, 3 ...
      const run = [one];
      for (let k = i + 1; k < openings.length && openings[k]!.sure < 3 && openings[k]!.top === run[run.length - 1]!.top + 1; k++) run.push(openings[k]!);
      const goesOn = openings[i + run.length]?.top === last + 1;
      // What came before may have been the parties: then this is the real clause 1.
      const parties = !goesOn && taken.every((earlier) => earlier.sure < one.sure || (earlier.sure < 3 && run.length >= 2 * last + 3));
      if (parties) {
        for (const earlier of taken) chosen.delete(earlier.at);
        taken = [];
        take(one);
        continue;
      }
      // It is a list. Where its items look otherwise from some number on, and that is the next clause, the list ended there.
      const after = run.slice(last);
      const ended = !goesOn && after.length >= 2 && after[0]!.sure > run[last - 1]!.sure && after[1]!.sure > run[last - 1]!.sure;
      i += (ended ? last : run.length) - 1;
      continue;
    }
    // It goes on with the list, unless it is also the next clause.
    if (one.afterItem && one.top !== last + 1) continue;
    if (one.dotless ? one.sure === 2 && one.top === last + 1 : one.top > last && (one.sure === 2 || one.top - last <= 3)) take(one);
  }
}

const PART_RE = /^\[?((?:Schedule|SCHEDULE|Exhibit|EXHIBIT|Annexe?|ANNEXE?|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(?:\d+[A-Z]?|[IVXLCDM]+|[A-Z](?:-\d+)?))(?=\s*[-:.(\u2013\u2014\]]|\s+["\u201C]?[A-Z]|$)/;

/** "(i) file an application; and/or" is an item, though it has a heading's style. */
const ITEM_RE = /^\([a-z]{1,4}\)|[;,](?:\s*(?:and|or|and\/or))?$/;

/** For each paragraph of one version: the name of the clause that it opens, if it opens one, and the schedule that it is in. */
function clauseStarters(texts: readonly string[], blocks: readonly IntelBlock[]): { labels: (string | undefined)[]; opens: ReadonlySet<number>; parts: (string | undefined)[] } {
  const flat = texts.map(squashWhitespace);
  const inText = blocks.map((block, i) => !!flat[i] && block.kind !== 'footnote' && block.kind !== 'running' && block.kind !== 'contents' && block.kind !== 'table_row' && !isTocLeaderLine(flat[i]!));
  // A schedule named twice in this way is named in the contents first: the last time is the schedule itself.
  const parts = new Map<string, number>();
  flat.forEach((text, i) => {
    const part = inText[i] && text.length <= 120 && PART_RE.exec(text);
    if (part) parts.set(part[1]!.toUpperCase(), i);
  });
  // Three in a row with nothing between them are a list of the schedules, not the schedules.
  const order = flat.flatMap((text, i) => (text && inText[i] ? [i] : []));
  const isPart = (i: number | undefined): boolean => i !== undefined && flat[i]!.length <= 120 && PART_RE.test(flat[i]!);
  const listed = new Set(order.filter((i, n) => isPart(i) && [[-2, -1], [-1, 1], [1, 2]].some((near) => near.every((d) => isPart(order[n + d])))));
  // Nor is Schedule 7, if Schedule 1 comes after it: that was the list too.
  const numbered = [...parts].map(([name, i]) => ({ i, sort: name.split(/\s+/)[0]!, n: parseInt(name.split(/\s+/)[1]!, 10) }));
  const opensPart = new Set(numbered.filter((one) => !listed.has(one.i) && !numbered.some((later) => later.i > one.i && later.sort === one.sort && later.n < one.n)).map((one) => one.i));

  const chosen = new Set<number>();
  const contents = new Set<number>();
  let openings: Opening[] = [];
  const partOf: (string | undefined)[] = [];
  let within: string | undefined;
  let firstTitle: string | undefined;
  let inList = false;
  let itemBefore = NaN;
  flat.forEach((text, at) => {
    if (inText[at] && opensPart.has(at)) {
      // Each schedule numbers its paragraphs from 1 again.
      openClauses(openings, chosen, contents);
      openings = [];
      inList = false;
      itemBefore = NaN;
      within = PART_RE.exec(text)![1]!.replace(/^\S+/, (word) => word[0]!.toUpperCase() + word.slice(1).toLowerCase());
    }
    const number = inText[at] && !opensPart.has(at) ? leadingNumberOf(text) : undefined;
    // "(1) ACME LIMITED" names a party or an item. Clauses are not numbered so.
    if (number && !/^\(\d+[A-Z]*\)/.test(text)) {
      const title = text.replace(/^\S+\s*/, '').replace(/\s*\d+$/, '').toLowerCase();
      const top = parseInt(number, 10);
      const certain = blocks[at]!.kind === 'heading' || /[.A-Z]/.test(number);
      // "1. pay the invoice;" and "2. Hosting; and" are items, and so is what comes after such an ending.
      const item = !certain && (inList || /^\S+\s+[a-z]/.test(text) || /[;,]$|[;,]\s*(?:and|or|and\/or)$/.test(text));
      inList = item && /[;,]$|[;,]\s*(?:and|or|and\/or)$/.test(text);
      const afterItem = !certain && itemBefore === top - 1;
      itemBefore = item || afterItem ? top : NaN;
      if (!item) {
        if (top === 1 && title) {
          // The contents ended with the schedules, and here the contract itself begins.
          if (within && title === firstTitle) within = undefined;
          firstTitle ??= title;
        }
        const next = texts.slice(at + 1, at + 8).findIndex((words, n) => words.trim() && blocks[at + 1 + n]!.kind !== 'running');
        const below = next < 0 ? undefined : flat[at + 1 + next]!;
        const titled = isNumberedTitle(text) || (/^\d+\s+[A-Z]/.test(text) && isNumberedTitle(text.replace(/^\d+/, '$&.')));
        const sure = certain ? 3 : titled && below !== undefined && parseInt(leadingNumberOf(below) ?? '', 10) !== top + 1 ? 2 : 1;
        openings.push({ at, top, sure, title, dotless: /^\d+\s/.test(text), afterItem });
      }
    }
    partOf[at] = within;
  });
  openClauses(openings, chosen, contents);

  const labels = flat.map((text, i) => {
    if (!text || contents.has(i) || blocks[i]!.kind === 'contents' || (inText[i] && isPart(i) && !opensPart.has(i))) return undefined;
    if (blocks[i]!.kind === 'table_row') {
      // A contract in two languages: "Artikel 7 Übertragung | Article 7 Transfer".
      const cells = texts[i]!.split(' | ').map(squashWhitespace).filter(Boolean);
      const title = cells.length > 1 && cells.every((cell) => cell.length <= 120) ? cells.find((cell) => /^\[?(?:Article|Section|Clause)\s+\d+[A-Za-z]?\.?\s+[[A-Z]/.test(cell)) : undefined;
      if (title) return extractClauseStarterLabel(title.replace(/^\[/, ''), true);
    }
    if (opensPart.has(i)) return extractClauseStarterLabel(text.replace(/^\[/, ''), true) ?? partOf[i];
    const number = leadingNumberOf(text);
    const dotless = number !== undefined && text.startsWith(`${number} `) && !number.includes('.');
    const label =
      extractClauseStarterLabel(dotless && chosen.has(i) ? text.replace(number, '$&.') : text, (blocks[i]!.kind === 'heading' && !ITEM_RE.test(text)) || (chosen.has(i) && (dotless || isNumberedTitle(text)))) ??
      (number && (chosen.has(i) || number.includes('.')) ? `Section ${number}` : undefined);
    // "Section 1" would send the reader to clause 1 of the contract.
    return label && partOf[i] ? `${partOf[i]}, ${label.replace(/^Section /, 'paragraph ')}` : label;
  });
  return { labels, opens: chosen, parts: partOf };
}

/**
 * Annotate every block with a human-readable `clauseLabel`.
 */
export function annotateClauseLabels(blocks: IntelBlock[]): IntelBlock[] {
  const projections = blocks.map(projectBlockText);
  const original = clauseStarters(versionTexts(projections, 'orig'), blocks);
  const modified = clauseStarters(versionTexts(projections, 'mod'), blocks);
  let active = 'Preamble';
  // The clause that went, for the paragraphs that went with it.
  let gone: string | undefined;

  return blocks.map((plain, i) => {
    const proj = projections[i]!;
    const part = (proj.modifiedText.trim() ? modified : original).parts[i];
    const block = { ...plain, part, opens: { orig: original.opens.has(i), mod: modified.opens.has(i) } };
    const modTrim = proj.modifiedText.trim();
    if (block.kind === 'footnote') {
      const m = LEADING_FOOTNOTE_NUM_RE.exec(modTrim || proj.originalText.trim());
      return { ...block, clauseLabel: m ? `Footnote ${m[1]}` : 'Footnotes' };
    }
    if (block.kind === 'running') return { ...block, clauseLabel: 'Header or footer' };
    if (block.kind === 'contents') return { ...block, clauseLabel: 'Contents' };
    if (!modTrim && proj.originalText.trim()) {
      gone = original.labels[i] ?? gone;
      return { ...block, clauseLabel: gone ?? active };
    }
    const label = modified.labels[i];
    if (label) {
      active = label;
      gone = undefined;
    }
    return { ...block, clauseLabel: active };
  });
}

/** Safe RegExp escaper. */
export function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
