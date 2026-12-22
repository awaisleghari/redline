/**
 * PR 1A — Deterministic Numbers, Dollars, Percentages & Deadlines Digest.
 *
 * Scans every changed block's projected `originalText` and `modifiedText`
 * for five structured legal categories:
 *   1. currency   — $, USD, CAD, GBP, EUR, £, €, ¥, French "1 000 $", written+figure
 *   2. percentage — %, per cent, percent, French "2,5 %", bps, basis points
 *   3. duration   — days, Business Days, months, years, hours, weeks, French jours
 *   4. date       — Month DD, YYYY; DD Month YYYY; DD/MM/YYYY; YYYY-MM-DD; French months
 *   5. threshold  — multipliers (3.5x) and ratios (1.25:1, 3.00 to 1.00)
 *
 * Only matches overlapping at least one changed span are surfaced, preventing
 * noise from untouched figures or bare clause/page numbering.
 */
import {
  buildContextSnippet,
  firstChangedStopInRange,
  normalizeCompareValue,
  overlapsChangedSpan,
  projectBlockText,
  type SpanRange,
} from './context';
import type { FigureCategory, FigureChange, FigureChangeKind, IntelBlock } from './types';

interface RawMatch {
  category: FigureCategory;
  start: number;
  end: number;
  text: string;
  stopId?: number;
}

const CATEGORY_PRIORITY: Record<FigureCategory, number> = {
  currency: 5,
  date: 4,
  percentage: 3,
  duration: 2,
  threshold: 1,
};

const EN_NUMBER_WORDS =
  '(?:one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|fourteen|fifteen|sixteen|seventeen|eighteen|nineteen|twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety|hundred|thousand|million|billion|half|quarter)';

const FR_NUMBER_WORDS =
  '(?:un|une|deux|trois|quatre|cinq|six|sept|huit|neuf|dix|onze|douze|quinze|vingt|trente|quarante|cinquante|soixante|cent|mille|million|millions|milliard|milliards)';

const CURRENCY_SYM = '(?:[$£€¥])';
const CURRENCY_CODE = '(?<![A-Za-z])(?:USD|CAD|EUR|GBP|AUD|CHF|JPY|NZD|HKD|SGD|US\\$|CA\\$|C\\$|A\\$)';
const MAGNITUDE = '(?:\\s*(?:thousand|million|billion|milliard|millions|milliards|[kKmMbB])\\b)?';
const NUM_STD = '\\d{1,3}(?:[,.\\s]\\d{3})*(?:[.,]\\d+)?|\\d+(?:[.,]\\d+)?';

const MONTHS_EN =
  '(?:January|February|March|April|May|June|July|August|September|October|November|December|Jan\\.?|Feb\\.?|Mar\\.?|Apr\\.?|Jun\\.?|Jul\\.?|Aug\\.?|Sep\\.?|Sept\\.?|Oct\\.?|Nov\\.?|Dec\\.?)';
const MONTHS_FR =
  '(?:janvier|f[eé]vrier|mars|avril|mai|juin|juillet|ao[uû]t|septembre|octobre|novembre|d[eé]cembre)';

const DURATION_UNITS_EN =
  '(?:business\\s+days?|calendar\\s+days?|trading\\s+days?|banking\\s+days?|working\\s+days?|hours?|days?|weeks?|months?|years?)';
const DURATION_UNITS_FR =
  '(?:jours?\\s+(?:ouvrables?|ouvr[eé]s?|calendaires?|civils?)|heures?|jours?|semaines?|mois|ans?|ann[eé]es?)';

// All patterns avoid nested quantifiers so matching stays linear-time on large contracts.
const PATTERNS: ReadonlyArray<{ category: FigureCategory; regex: RegExp }> = [
  // Written-out amount paired with parenthetical figure, e.g. "five million dollars ($5,000,000)"
  {
    category: 'currency',
    regex: new RegExp(
      `\\b${EN_NUMBER_WORDS}(?:[\\s-]${EN_NUMBER_WORDS}){0,4}\\s+(?:dollars?|pounds?|euros?|pesos?|yen|francs?)(?:\\s+(?:USD|CAD|EUR|GBP|U\\.S\\.|Canadian))?\\s*\\(\\s*(?:${CURRENCY_CODE}\\s*)?${CURRENCY_SYM}?\\s*(?:${NUM_STD})${MAGNITUDE}\\s*(?:${CURRENCY_SYM}|${CURRENCY_CODE})?\\s*\\)`,
      'gi',
    ),
  },
  // French written-out amount paired with parenthetical figure
  {
    category: 'currency',
    regex: new RegExp(
      `\\b${FR_NUMBER_WORDS}(?:[\\s-]${FR_NUMBER_WORDS}){0,4}\\s+(?:dollars?|euros?|livres?|francs?)(?:\\s+(?:canadiens?|am[eé]ricains?|CAD|USD|EUR))?\\s*\\(\\s*(?:${NUM_STD})\\s*(?:${CURRENCY_SYM}|${CURRENCY_CODE})\\s*\\)`,
      'gi',
    ),
  },
  // Prefix symbol or code: "$5,000,000", "USD 2.5 million", "EUR 2,5 millions", "CAD 500k", "£100,000", "€1.2M"
  {
    category: 'currency',
    regex: new RegExp(
      `(?:${CURRENCY_CODE}\\s*${CURRENCY_SYM}?\\s*|(?<![A-Za-z])${CURRENCY_SYM}\\s*)(?:\\d{1,3}(?:[,.\\s]\\d{3})+(?:[.,]\\d+)?|\\d+(?:[.,]\\d+)?)${MAGNITUDE}`,
      'g',
    ),
  },
  // Trailing symbol or code (French/Canadian "1 000 $", "5 000 000 $", "100 CAD")
  {
    category: 'currency',
    regex: new RegExp(
      `\\b(?:\\d{1,3}(?:\\s\\d{3})+(?:,\\d+)?|\\d{1,3}(?:,\\d{3})+(?:\\.\\d+)?|\\d+(?:[.,]\\d+)?)${MAGNITUDE}\\s*(?:[$£€¥]|\\b(?:USD|CAD|EUR|GBP)\\b)`,
      'g',
    ),
  },
  // ISO date: 2026-12-31
  {
    category: 'date',
    regex: /\b\d{4}-(?:0?[1-9]|1[0-2])-(?:0?[1-9]|[12]\d|3[01])\b/g,
  },
  // Numeric slash/dash date: 31/12/2026, 12/31/2026
  {
    category: 'date',
    regex: /\b(?:0?[1-9]|[12]\d|3[01])[/.](?:0?[1-9]|1[0-2])[/.](?:19|20)\d{2}\b|\b(?:0?[1-9]|1[0-2])[/.](?:0?[1-9]|[12]\d|3[01])[/.](?:19|20)\d{2}\b/g,
  },
  // English "December 31, 2026"
  {
    category: 'date',
    regex: new RegExp(`\\b${MONTHS_EN}\\s+(?:0?[1-9]|[12]\\d|3[01])(?:st|nd|rd|th)?,?\\s+(?:19|20)\\d{2}\\b`, 'gi'),
  },
  // English/French "31 December 2026", "31 décembre 2026", "1er janvier 2027"
  {
    category: 'date',
    regex: new RegExp(`\\b(?:0?[1-9]|[12]\\d|3[01])(?:er|st|nd|rd|th)?\\s+(?:${MONTHS_EN}|${MONTHS_FR})\\s+(?:19|20)\\d{2}\\b`, 'gi'),
  },
  // Percentages & basis points: "15%", "2.5 per cent", "2,5 %", "250 bps", "50 b.p.", "50 basis points"
  {
    category: 'percentage',
    regex: /\b\d+(?:[.,]\d+)?\s*(?:%|(?:per\s+cent|percent|pour\s+cent|bps|basis\s+points?|points?\s+de\s+base)\b|b\.p\.(?!\w))/gi,
  },
  // Word + parenthetical numeral duration: "six (6) months", "trente (30) jours"
  {
    category: 'duration',
    regex: new RegExp(
      `\\b(?:${EN_NUMBER_WORDS}|${FR_NUMBER_WORDS})(?:[\\s-](?:${EN_NUMBER_WORDS}|${FR_NUMBER_WORDS})){0,2}\\s*\\(\\s*\\d+\\s*\\)\\s*(?:${DURATION_UNITS_EN}|${DURATION_UNITS_FR})\\b`,
      'gi',
    ),
  },
  // Numeral + parenthetical word duration: "30 (thirty) days"
  {
    category: 'duration',
    regex: new RegExp(
      `\\b\\d+(?:[.,]\\d+)?\\s*\\(\\s*(?:${EN_NUMBER_WORDS}|${FR_NUMBER_WORDS})(?:[\\s-](?:${EN_NUMBER_WORDS}|${FR_NUMBER_WORDS})){0,2}\\s*\\)\\s*(?:${DURATION_UNITS_EN}|${DURATION_UNITS_FR})\\b`,
      'gi',
    ),
  },
  // Numeric durations & hyphenated modifiers: "30 days", "1,5 mois", "10 Business Days", "30-day", "30 jours", "10 jours ouvrables"
  {
    category: 'duration',
    regex: new RegExp(
      `\\b\\d+(?:[.,]\\d+)?(?:[\\s-]+(?:${DURATION_UNITS_EN}|${DURATION_UNITS_FR}))\\b`,
      'gi',
    ),
  },
  // Thresholds / multipliers / ratios: "3.5x", "4,0×", "1.25:1", "3.00 to 1.00"
  {
    category: 'threshold',
    regex: /\b\d+(?:[.,]\d+)?\s*[xX\u00D7](?!\w)|\b\d+(?:[.,]\d+)?\s*:\s*\d+(?:[.,]\d+)?\b|\b\d+\.\d+\s+to\s+\d+\.\d+\b/g,
  },
];

const NON_RATIO_BEFORE_RE = /\b(?:pages?|pp\.?|lines?|sections?|clauses?|articles?|items?|exhibits?|schedules?|annexes?)\s+$/i;
const CLOCK_AFTER_RE = /^\s*(?:a\.?m\.?|p\.?m\.?|hrs?|EST|EDT|PST|PDT|UTC|GMT)\b/i;

function trimTrailingPunctuation(text: string, start: number, end: number): { start: number; end: number; text: string } {
  let s = start;
  let e = end;
  while (s < e && /\s/.test(text[s]!)) s += 1;
  while (e > s && /[\s,;]/.test(text[e - 1]!)) e -= 1;
  while (e > s && text[e - 1] === '.' && !/b\.p\.$/i.test(text.slice(s, e))) e -= 1;
  return { start: s, end: e, text: text.slice(s, e) };
}

function findTouchedMatches(text: string, ranges: SpanRange[]): RawMatch[] {
  const candidates: RawMatch[] = [];
  for (const { category, regex } of PATTERNS) {
    regex.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = regex.exec(text)) !== null) {
      const trimmed = trimTrailingPunctuation(text, m.index, m.index + m[0].length);
      if (!trimmed.text) continue;

      if (category === 'threshold') {
        if (/^\d+\.\d+$/.test(trimmed.text)) continue;
        // Skip clock times ("5:00 p.m.") and prose ranges ("pages 1 to 10", "lines 4.1 to 4.3")
        const after = text.slice(trimmed.end, trimmed.end + 16);
        const before = text.slice(Math.max(0, trimmed.start - 20), trimmed.start);
        if (trimmed.text.includes(':') && CLOCK_AFTER_RE.test(after)) continue;
        if (/\bto\b/i.test(trimmed.text) && NON_RATIO_BEFORE_RE.test(before)) continue;
      }

      if (!overlapsChangedSpan(ranges, trimmed.start, trimmed.end)) continue;

      candidates.push({
        category,
        start: trimmed.start,
        end: trimmed.end,
        text: trimmed.text,
        stopId: firstChangedStopInRange(ranges, trimmed.start, trimmed.end),
      });
    }
  }

  // Deduplicate overlapping matches by category priority, then longest span.
  candidates.sort((a, b) => {
    const pDiff = CATEGORY_PRIORITY[b.category] - CATEGORY_PRIORITY[a.category];
    if (pDiff !== 0) return pDiff;
    const lenDiff = (b.end - b.start) - (a.end - a.start);
    if (lenDiff !== 0) return lenDiff;
    return a.start - b.start;
  });

  const kept: RawMatch[] = [];
  for (const c of candidates) {
    const overlaps = kept.some((k) => c.start < k.end && c.end > k.start);
    if (!overlaps) kept.push(c);
  }
  kept.sort((a, b) => a.start - b.start);
  return kept;
}

/**
 * Extract structured commercial figure/date changes from all blocks in a
 * `LegalInsightsDoc`. Assumes `blocks` have already been annotated with
 * `clauseLabel` via `annotateClauseLabels`.
 */
export function extractFigureChanges(blocks: IntelBlock[]): FigureChange[] {
  const results: FigureChange[] = [];
  let nextId = 1;

  for (const block of blocks) {
    const proj = projectBlockText(block);
    if (!proj.hasChange) continue;

    const origMatches = findTouchedMatches(proj.originalText, proj.origSpanRanges);
    const modMatches = findTouchedMatches(proj.modifiedText, proj.modSpanRanges);
    if (origMatches.length === 0 && modMatches.length === 0) continue;

    const clauseLabel = block.clauseLabel ?? 'Preamble';
    const usedMod = new Set<number>();

    // Pair original and modified matches by shared category and proximity.
    // Normalize relative positions by text length so insertions earlier in the
    // paragraph don't break pairing of later figures.
    const origLen = Math.max(1, proj.originalText.length);
    const modLen = Math.max(1, proj.modifiedText.length);

    interface PairCandidate {
      oi: number;
      mi: number;
      score: number;
    }

    const pairCandidates: PairCandidate[] = [];
    for (let oi = 0; oi < origMatches.length; oi++) {
      const om = origMatches[oi]!;
      const oRel = om.start / origLen;
      for (let mi = 0; mi < modMatches.length; mi++) {
        const mm = modMatches[mi]!;
        if (om.category !== mm.category) continue;
        const mRel = mm.start / modLen;
        const relDist = Math.abs(oRel - mRel);
        const absDist = Math.abs(om.start - mm.start);
        // Prefer same relative position; reject wildly distant figures unless they're the only pair.
        if (origMatches.length > 1 || modMatches.length > 1) {
          if (relDist > 0.4 && absDist > 80) continue;
        }
        pairCandidates.push({ oi, mi, score: relDist * 100 + absDist * 0.05 });
      }
    }
    pairCandidates.sort((a, b) => a.score - b.score);

    const pairedOrig = new Set<number>();
    const pairs: Array<{ om: RawMatch; mm: RawMatch }> = [];
    for (const c of pairCandidates) {
      if (pairedOrig.has(c.oi) || usedMod.has(c.mi)) continue;
      pairedOrig.add(c.oi);
      usedMod.add(c.mi);
      pairs.push({ om: origMatches[c.oi]!, mm: modMatches[c.mi]! });
    }

    // Emit in document reading order.
    type PendingEntry = { sortPos: number; change: FigureChange };
    const pending: PendingEntry[] = [];

    for (const { om, mm } of pairs) {
      if (normalizeCompareValue(om.text) === normalizeCompareValue(mm.text)) continue;
      const stopId = mm.stopId ?? om.stopId;
      pending.push({
        sortPos: mm.start,
        change: {
          id: `fig-${nextId++}`,
          clauseLabel,
          page: block.page,
          category: mm.category,
          changeKind: 'modified' as FigureChangeKind,
          before: om.text,
          after: mm.text,
          contextSnippet: buildContextSnippet(proj.modifiedText, mm.start, mm.end),
          jump: {
            stopId,
            blockIndex: block.index,
            page: block.page,
            highlightText: mm.text,
          },
        },
      });
    }

    for (let oi = 0; oi < origMatches.length; oi++) {
      if (pairedOrig.has(oi)) continue;
      const om = origMatches[oi]!;
      pending.push({
        sortPos: om.start,
        change: {
          id: `fig-${nextId++}`,
          clauseLabel,
          page: block.page,
          category: om.category,
          changeKind: 'removed',
          before: om.text,
          after: null,
          contextSnippet: buildContextSnippet(proj.originalText, om.start, om.end),
          jump: {
            stopId: om.stopId,
            blockIndex: block.index,
            page: block.page,
            highlightText: om.text,
          },
        },
      });
    }

    for (let mi = 0; mi < modMatches.length; mi++) {
      if (usedMod.has(mi)) continue;
      const mm = modMatches[mi]!;
      pending.push({
        sortPos: mm.start,
        change: {
          id: `fig-${nextId++}`,
          clauseLabel,
          page: block.page,
          category: mm.category,
          changeKind: 'added',
          before: null,
          after: mm.text,
          contextSnippet: buildContextSnippet(proj.modifiedText, mm.start, mm.end),
          jump: {
            stopId: mm.stopId,
            blockIndex: block.index,
            page: block.page,
            highlightText: mm.text,
          },
        },
      });
    }

    pending.sort((a, b) => a.sortPos - b.sortPos);
    for (const p of pending) results.push(p.change);
  }

  return results;
}
