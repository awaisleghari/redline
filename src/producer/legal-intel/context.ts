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
    .replace(/[\u00AD\u200B\u200C\u200D\uFEFF]/g, '')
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
  /^\s*(\d+(?:\.\d+){1,4})\.?(?:\s+([A-Z\u00C0-\u00DE][^\n]{0,80})|\s*)$/;

const LEADING_SIMPLE_NUM_HEADING_RE =
  /^\s*(\d{1,3})\.\s+([A-Z\u00C0-\u00DE][A-Za-z\u00C0-\u00FF0-9&,'"\s/-]{1,65})$/;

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
 * The number a paragraph begins with: "4.2 Interest", "6. Term", "(1.5) Notices", "12) Costs". Many contracts number
 * their clauses without Word's heading styles, and a PDF has no styles at all.
 */
export function leadingNumberOf(text: string): string | undefined {
  return /^\s*\(?(\d{1,3}(?:\.\d{1,3}){0,4})[.)]{0,2}(?=\s+["(]?[A-Z\u00C0-\u00DE]|\s*$)/.exec(text)?.[1];
}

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

/**
 * Annotate every block with a human-readable `clauseLabel`.
 *
 * A 100%-deleted block receives its own original clause label for findings
 * inside that block, but does NOT overwrite the active label for subsequent
 * surviving blocks.
 */
export function annotateClauseLabels(blocks: IntelBlock[]): IntelBlock[] {
  let activeLabel = 'Preamble';
  // The top-level clause reached so far. "3." opens clause 3 only after clause 2: any other lone number is an item of a list.
  let reached = 0;
  const starterOf = (text: string, isHeading: boolean): string | undefined => {
    const number = leadingNumberOf(squashWhitespace(text));
    const top = number === undefined ? 0 : parseInt(number, 10);
    const opensNext = number !== undefined && !number.includes('.') && top === reached + 1;
    const label =
      extractClauseStarterLabel(text, isHeading || (opensNext && isNumberedTitle(text))) ??
      (opensNext || number?.includes('.') ? `Section ${number}` : undefined);
    if (label && number !== undefined && (isHeading || opensNext || top === reached + 1)) reached = top;
    return label;
  };

  const projections = blocks.map(projectBlockText);
  const modified = versionTexts(projections, 'mod');

  return blocks.map((block, i) => {
    const proj = projections[i]!;
    const modTrim = modified[i]!.trim();
    const origTrim = proj.originalText.trim();

    if (block.kind === 'footnote') {
      const m = LEADING_FOOTNOTE_NUM_RE.exec(modTrim || origTrim);
      const label = m ? `Footnote ${m[1]}` : 'Footnotes';
      return { ...block, clauseLabel: label };
    }

    const isFullyDeleted = modTrim.length === 0 && origTrim.length > 0;
    const isHeading = block.kind === 'heading';

    if (isFullyDeleted) {
      const before = reached;
      const deletedLabel = starterOf(origTrim, isHeading);
      reached = before; // the clause after it takes its number
      return { ...block, clauseLabel: deletedLabel ?? activeLabel };
    }

    const starter = starterOf(modTrim, isHeading);
    if (starter) {
      activeLabel = starter;
    }

    return { ...block, clauseLabel: activeLabel };
  });
}

/** Safe RegExp escaper. */
export function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}
