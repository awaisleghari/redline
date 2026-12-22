/**
 * PR 1B — Deterministic Defined-Term Ripple Checker.
 *
 * Detects defined terms in both dedicated definitions sections
 * (`"Term" means...`, `"Term" shall mean...`, `"Term" has the meaning...`,
 * French `« Terme » désigne...`) and inline parenthetical definitions
 * (`(the "Buyer")`, `("Confidential Information")`, `(each, a "Party")`,
 * `(le « Vendeur »)`).
 *
 * Flags every defined term whose definition was modified, added, or deleted,
 * then locates every whole-word case-sensitive usage (plus safe simple plural)
 * in other clauses across the modified document.
 */
import {
  buildContextSnippet,
  escapeRegExp,
  firstBlockChangeStop,
  firstChangedStopInRange,
  overlapsChangedSpan,
  projectBlockText,
  squashWhitespace,
  type BlockProjection,
} from './context';
import type { DefinedTermRipple, DefinedTermStatus, DefinedTermUsage, IntelBlock } from './types';

interface FoundDef {
  term: string;
  start: number;
  end: number;
  /** End offset of the clause/sentence governed by this definition (for edit overlap). */
  scopeStart: number;
  scopeEnd: number;
  kind: 'dedicated' | 'inline';
}

const QUOTE_OPEN = '["\u00AB]';
const QUOTE_CLOSE = '["\u00BB]';

// Dedicated definition: "Term" means / shall mean / has the meaning / French désigne / signifie / s'entend de
const DEDICATED_DEF_RE = new RegExp(
  `${QUOTE_OPEN}\\s*([^"\u00AB\u00BB\\n]{2,80}?)\\s*${QUOTE_CLOSE}\\s+(?:shall\\s+mean|means|is\\s+defined\\s+as|has\\s+the\\s+meaning|shall\\s+have\\s+the\\s+meaning|refers\\s+to|includes?|d[eé]signe|signifie|s'entend\\s+d[eu])\\b`,
  'gi',
);

// Inline parenthetical definition: (the "Buyer"), ("Confidential Information"), (each, a "Party"), (ci-après l'« Acheteur »)
const INLINE_DEF_RE = new RegExp(
  `\\(\\s*(?:(?:each\\s*,?\\s*)?(?:collectively\\s*,?\\s*)?(?:individually\\s*,?\\s*)?(?:ci-apr[eè]s\\s+(?:d[eé]sign[eé]e?s?\\s+)?)?(?:(?:the|a|an|le|la|les|un|une|chaque|chacune?)\\s+|l'\\s*))?${QUOTE_OPEN}\\s*([^"\u00AB\u00BB\\n]{2,80}?)\\s*${QUOTE_CLOSE}(?:\\s*,|\\s+or\\b|\\s+and\\b|\\s*\\))`,
  'gi',
);

// Secondary inline definition inside the same parenthesis: e.g. `(each, a "Party" and collectively, the "Parties")`
const INLINE_PAREN_BLOCK_RE = /\(([^()\n]{3,160})\)/g;
const QUOTED_IN_PAREN_RE = new RegExp(
  `(?:(?:the|a|an|le|la|les|un|une|as\\s+(?:the|a|an))\\s+|l'\\s*)${QUOTE_OPEN}\\s*([^"\u00AB\u00BB\\n]{2,80}?)\\s*${QUOTE_CLOSE}`,
  'gi',
);

const STOP_TERMS = new Set(['agreement', 'section', 'article', 'clause', 'schedule', 'exhibit', 'annex', 'appendix', 'the', 'and', 'or']);

function isValidDefinedTerm(raw: string): boolean {
  const term = squashWhitespace(raw);
  if (term.length < 2 || term.length > 80) return false;
  // Must start with an uppercase letter (or accented uppercase) — filters out "as is", "for cause", etc.
  if (!/^[A-Z\u00C0-\u00DE]/.test(term)) return false;
  // Reject bare acronyms/single letters that are only 1 character
  if (term.replace(/[^A-Za-z\u00C0-\u00FF]/g, '').length < 2) return false;
  // Reject quoted sentences containing sentence punctuation
  if (/[.;!?]/.test(term)) return false;
  // Allow at most 8 words so quoted clauses aren't treated as defined terms
  const words = term.split(/\s+/);
  if (words.length > 8) return false;
  if (STOP_TERMS.has(term.toLowerCase()) && words.length === 1) return false;
  return true;
}

/** Expand a term definition scope to the end of its sentence (stopping at `. ` or end of block, not `;`). */
function findSentenceBounds(text: string, start: number, end: number): { scopeStart: number; scopeEnd: number } {
  let scopeStart = start;
  for (let i = start - 1; i >= 0; i--) {
    const ch = text[i]!;
    if (ch === '.' && (i + 1 >= text.length || /\s/.test(text[i + 1]!))) {
      scopeStart = i + 1;
      break;
    }
    if (i === 0) scopeStart = 0;
  }
  let scopeEnd = text.length;
  for (let i = end; i < text.length; i++) {
    const ch = text[i]!;
    if (ch === '.' && (i + 1 >= text.length || /\s/.test(text[i + 1]!))) {
      scopeEnd = i + 1;
      break;
    }
  }
  return { scopeStart, scopeEnd };
}

function extractDefinitionsInText(text: string): FoundDef[] {
  const found: FoundDef[] = [];
  const seen = new Set<string>();

  const push = (termRaw: string, start: number, end: number, scopeStart: number, scopeEnd: number, kind: FoundDef['kind']): void => {
    const term = squashWhitespace(termRaw);
    if (!isValidDefinedTerm(term)) return;
    const key = `${term}@${start}`;
    if (seen.has(key)) return;
    seen.add(key);
    found.push({ term, start, end, scopeStart, scopeEnd, kind });
  };

  DEDICATED_DEF_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = DEDICATED_DEF_RE.exec(text)) !== null) {
    const termRaw = m[1]!;
    const bounds = findSentenceBounds(text, m.index, m.index + m[0].length);
    push(termRaw, m.index, m.index + m[0].length, bounds.scopeStart, bounds.scopeEnd, 'dedicated');
  }

  INLINE_DEF_RE.lastIndex = 0;
  while ((m = INLINE_DEF_RE.exec(text)) !== null) {
    const termRaw = m[1]!;
    // Inline definitions use a tight scope around the quoted term and its parenthetical.
    push(termRaw, m.index, m.index + m[0].length, m.index, m.index + m[0].length, 'inline');
  }

  INLINE_PAREN_BLOCK_RE.lastIndex = 0;
  while ((m = INLINE_PAREN_BLOCK_RE.exec(text)) !== null) {
    const inside = m[1]!;
    if (!/["\u00AB\u00BB]/.test(inside)) continue;
    const baseOffset = m.index + 1;
    QUOTED_IN_PAREN_RE.lastIndex = 0;
    let q: RegExpExecArray | null;
    while ((q = QUOTED_IN_PAREN_RE.exec(inside)) !== null) {
      const start = baseOffset + q.index;
      const end = start + q[0].length;
      push(q[1]!, start, end, start, end, 'inline');
    }
  }

  // Deduplicate exact same term at overlapping offsets (prefer dedicated over inline).
  found.sort((a, b) => {
    if (a.term !== b.term) return a.start - b.start;
    if (a.kind !== b.kind) return a.kind === 'dedicated' ? -1 : 1;
    return a.start - b.start;
  });
  const deduped: FoundDef[] = [];
  for (const f of found) {
    if (deduped.some((d) => d.term === f.term && Math.abs(d.start - f.start) < 25)) continue;
    deduped.push(f);
  }
  return deduped;
}

/** Build a case-sensitive whole-word Unicode regex matching `term` and safe simple plurals. */
function buildTermUsageRegex(term: string): RegExp {
  const escaped = escapeRegExp(term);
  let pattern = escaped;

  // Handle simple legal plurals safely on the final word (e.g. Party -> Parties, Seller -> Sellers)
  const words = term.split(/\s+/);
  const last = words[words.length - 1] ?? '';
  if (/^[A-Z][a-z]{2,}$/.test(last)) {
    const prefix = words.length > 1 ? `${words.slice(0, -1).map(escapeRegExp).join('\\s+')}\\s+` : '';
    const lastEsc = escapeRegExp(last);
    if (/[bcdfghjklmnpqrstvwxz]y$/.test(last)) {
      const stem = escapeRegExp(last.slice(0, -1));
      pattern = `${prefix}(?:${lastEsc}|${stem}ies)`;
    } else if (!/(?:s|x|z|ch|sh)$/.test(last)) {
      pattern = `${prefix}${lastEsc}s?`;
    }
  }

  return new RegExp(`(?<![\\p{L}\\p{N}_])(?:${pattern})(?![\\p{L}\\p{N}_])`, 'gu');
}

function makeDefKey(term: string): string {
  return term;
}

/**
 * Find every defined term whose definition was added, deleted, or modified,
 * and locate every usage in other clauses of the modified document.
 */
export function extractDefinedTermRipples(blocks: IntelBlock[]): DefinedTermRipple[] {
  const projections: BlockProjection[] = blocks.map(projectBlockText);

  interface ChangedDefRecord {
    term: string;
    status: DefinedTermStatus;
    block: IntelBlock;
    proj: BlockProjection;
    beforeSnippet: string;
    afterSnippet: string;
    stopId?: number;
  }

  const changedDefs = new Map<string, ChangedDefRecord>();

  const recordChanged = (next: ChangedDefRecord): void => {
    const existing = changedDefs.get(next.term);
    if (!existing) {
      changedDefs.set(next.term, next);
      return;
    }
    // Reconcile moved or deleted+re-added definitions across blocks.
    if (
      (existing.status === 'deleted' && next.status === 'added') ||
      (existing.status === 'added' && next.status === 'deleted')
    ) {
      const delRec = existing.status === 'deleted' ? existing : next;
      const addRec = existing.status === 'added' ? existing : next;
      if (squashWhitespace(delRec.beforeSnippet) === squashWhitespace(addRec.afterSnippet)) {
        // Pure move with zero wording change — not a substantive definition edit.
        changedDefs.delete(next.term);
        return;
      }
      changedDefs.set(next.term, {
        term: next.term,
        status: 'modified',
        block: addRec.block,
        proj: addRec.proj,
        beforeSnippet: delRec.beforeSnippet,
        afterSnippet: addRec.afterSnippet,
        stopId: addRec.stopId ?? delRec.stopId,
      });
    }
  };

  for (let bi = 0; bi < blocks.length; bi++) {
    const block = blocks[bi]!;
    const proj = projections[bi]!;
    if (!proj.hasChange) continue;

    const origDefs = extractDefinitionsInText(proj.originalText);
    const modDefs = extractDefinitionsInText(proj.modifiedText);
    const origByTerm = new Map(origDefs.map((d) => [makeDefKey(d.term), d]));
    const modByTerm = new Map(modDefs.map((d) => [makeDefKey(d.term), d]));

    const allTerms = new Set([...origByTerm.keys(), ...modByTerm.keys()]);
    for (const term of allTerms) {
      const od = origByTerm.get(term);
      const md = modByTerm.get(term);

      if (md && !od) {
        const stopId =
          firstChangedStopInRange(proj.modSpanRanges, md.scopeStart, md.scopeEnd) ??
          firstBlockChangeStop(block);
        recordChanged({
          term,
          status: 'added',
          block,
          proj,
          beforeSnippet: '',
          afterSnippet: buildContextSnippet(proj.modifiedText, md.start, md.end, 160),
          stopId,
        });
        continue;
      }

      if (od && !md) {
        const stopId =
          firstChangedStopInRange(proj.origSpanRanges, od.scopeStart, od.scopeEnd) ??
          firstBlockChangeStop(block);
        recordChanged({
          term,
          status: 'deleted',
          block,
          proj,
          beforeSnippet: buildContextSnippet(proj.originalText, od.start, od.end, 160),
          afterSnippet: '',
          stopId,
        });
        continue;
      }

      if (od && md) {
        const origTouched = overlapsChangedSpan(proj.origSpanRanges, od.scopeStart, od.scopeEnd);
        const modTouched = overlapsChangedSpan(proj.modSpanRanges, md.scopeStart, md.scopeEnd);
        if (!origTouched && !modTouched) continue;

        const stopId =
          firstChangedStopInRange(proj.origSpanRanges, od.scopeStart, od.scopeEnd) ??
          firstChangedStopInRange(proj.modSpanRanges, md.scopeStart, md.scopeEnd) ??
          firstBlockChangeStop(block);

        recordChanged({
          term,
          status: 'modified',
          block,
          proj,
          beforeSnippet: buildContextSnippet(proj.originalText, od.start, od.end, 160),
          afterSnippet: buildContextSnippet(proj.modifiedText, md.start, md.end, 160),
          stopId,
        });
      }
    }
  }

  const ripples: DefinedTermRipple[] = [];
  let nextId = 1;

  for (const def of changedDefs.values()) {
    const usageRe = buildTermUsageRegex(def.term);
    const usages: DefinedTermUsage[] = [];
    let usageCount = 0;

    for (let bi = 0; bi < blocks.length; bi++) {
      // Never count the definition's own block as a ripple usage.
      if (bi === def.block.index) continue;
      const targetBlock = blocks[bi]!;
      if (targetBlock.kind === 'contents') continue;
      const targetProj = projections[bi]!;
      const text = targetProj.modifiedText;
      if (!text) continue;

      usageRe.lastIndex = 0;
      let countInBlock = 0;
      let firstStart = -1;
      let firstEnd = -1;
      let m: RegExpExecArray | null;
      while ((m = usageRe.exec(text)) !== null) {
        countInBlock += 1;
        if (firstStart === -1) {
          firstStart = m.index;
          firstEnd = m.index + m[0].length;
        }
      }
      if (countInBlock === 0) continue;

      usageCount += countInBlock;
      usages.push({
        clauseLabel: targetBlock.clauseLabel ?? 'Preamble',
        page: targetBlock.page,
        snippet: buildContextSnippet(text, firstStart, firstEnd, 140),
        occurrenceCount: countInBlock,
        jump: {
          blockIndex: targetBlock.index,
          page: targetBlock.page,
          highlightText: def.term,
        },
      });
    }

    ripples.push({
      id: `term-${nextId++}`,
      term: def.term,
      status: def.status,
      definitionClauseLabel: def.block.clauseLabel ?? 'Preamble',
      definitionPage: def.block.page,
      beforeSnippet: def.beforeSnippet,
      afterSnippet: def.afterSnippet,
      diffSpans: def.block.spans,
      usageCount,
      usages,
      definitionJump: {
        stopId: def.stopId,
        blockIndex: def.block.index,
        page: def.block.page,
        highlightText: def.term,
      },
    });
  }

  // Sort by highest ripple usage count first, then by document order.
  ripples.sort((a, b) => {
    if (b.usageCount !== a.usageCount) return b.usageCount - a.usageCount;
    return a.definitionJump.blockIndex - b.definitionJump.blockIndex;
  });

  return ripples;
}
