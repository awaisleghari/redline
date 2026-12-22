/**
 * PR 1C — Deterministic Broken Cross-Reference & Schedule Audit.
 *
 * Builds target inventories for both the original and modified documents,
 * scans internal references (including compound lists like "Sections 4.1 and 4.2",
 * Roman numeral normalization "Article IV" == "Article 4", and French "article"/"annexe"),
 * excludes external statutory/agreement references ("of the Internal Revenue Code"),
 * detects:
 *   - Broken references (error)
 *   - Renumbered / shifted targets (warning)
 *   - Word REF / NOTEREF / PAGEREF field errors (error)
 */
import {
  buildContextSnippet,
  firstChangedStopInRange,
  isNumberedTitle,
  isTocLeaderLine,
  leadingNumberOf,
  overlapsChangedSpan,
  projectBlockText,
  squashWhitespace,
  versionTexts,
  type BlockProjection,
} from './context';
import type { CrossRefIssue, IntelBlock, WordFieldRef } from './types';

type RefKind = 'section' | 'article' | 'clause' | 'schedule' | 'exhibit' | 'annex' | 'appendix' | 'attachment';

interface TargetRecord {
  key: string;
  baseKey: string;
  kind: RefKind;
  number: string;
  display: string;
  blockIndex: number;
  page: number;
  titleFingerprint: string;
  /** It has a number but no word before it ("4.2 Interest"): a clause, section or article 4.2, as the contract calls it. */
  bare?: boolean;
}

interface ParsedRef {
  kind: RefKind;
  number: string;
  subclause?: string;
  key: string;
  baseKey: string;
  display: string;
  start: number;
  end: number;
}

function normalizeKind(raw: string): RefKind {
  const lower = raw.toLowerCase();
  if (lower.startsWith('art')) return 'article';
  if (lower.startsWith('sec')) return 'section';
  if (lower.startsWith('cla')) return 'clause';
  if (lower.startsWith('sch')) return 'schedule';
  if (lower.startsWith('exh')) return 'exhibit';
  if (lower.startsWith('annex')) return 'annex';
  if (lower.startsWith('app')) return 'appendix';
  return 'attachment';
}

function kindDisplay(kind: RefKind): string {
  return kind.charAt(0).toUpperCase() + kind.slice(1);
}

const ROMAN_MAP: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100, D: 500, M: 1000 };

function romanToInt(roman: string): number | null {
  const upper = roman.toUpperCase();
  if (!/^[IVXLCDM]+$/.test(upper)) return null;
  let total = 0;
  for (let i = 0; i < upper.length; i++) {
    const cur = ROMAN_MAP[upper[i]!] ?? 0;
    const next = ROMAN_MAP[upper[i + 1] ?? ''] ?? 0;
    if (cur < next) total -= cur;
    else total += cur;
  }
  return total > 0 && total <= 500 ? total : null;
}

function normalizeNumber(kind: RefKind, rawNum: string): string {
  const trimmed = rawNum.trim().replace(/\.+$/, '');
  // Normalize Roman numerals for Articles (e.g. Article IV -> 4) so IV matches 4.
  if (kind === 'article' && /^[IVXLCDM]+$/i.test(trimmed)) {
    const asInt = romanToInt(trimmed);
    if (asInt !== null) return String(asInt);
  }
  return trimmed.toLowerCase();
}

function makeTargetKey(kind: RefKind, rawNum: string, subclause?: string): { key: string; baseKey: string; number: string } {
  const number = normalizeNumber(kind, rawNum);
  const baseKey = `${kind}:${number}`;
  if (subclause) {
    return { key: `${baseKey}(${subclause.toLowerCase()})`, baseKey, number };
  }
  return { key: baseKey, baseKey, number };
}

function titleFingerprintOf(rest: string): string {
  const cleaned = squashWhitespace(rest)
    .toLowerCase()
    .replace(/^[:.\-\s]+/, '')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  // First 5 meaningful words identify a clause's subject without sensitivity to minor edits.
  return cleaned.split(' ').filter((w) => w.length > 1).slice(0, 5).join(' ');
}

/** "Schedule 1A", "Exhibit B (Form of Notice)": a paragraph that begins with the name of a part and is not a sentence about it. */
const NAMED_PART_RE = /^\s*(Article|Section|Clause|Schedule|Exhibit|Annexe?|Appendix|Attachment)\s+(\d+(?:\.\d+)*[A-Z]?|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?![\w])(?!\s+[a-z])/i;

const TARGET_KEYWORD_RE =
  /^\s*(Article|ARTICLE|Section|SECTION|Clause|CLAUSE|Schedule|SCHEDULE|Exhibit|EXHIBIT|Annex|ANNEX|Annexe|ANNEXE|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(\d+(?:\.\d+)*|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\s*[(]([a-zA-Z0-9]+)[)])?(?:\s*[:.\-\u2013\u2014]?\s*(.*))?$/;

const TARGET_NUMERIC_RE = /^\s*(\d+[A-Z]?(?:\.\d+[A-Z]?){1,4})\.?(?:\s+(.*)|\s*)$/;
const TARGET_SIMPLE_NUM_HEADING_RE = /^\s*(\d{1,3}[A-Z]?)\.\s+(.*)$/;
// "(a) ", and at the start of a paragraph also "a) " and "a. ".
const INLINE_SUBCLAUSE_RE = /(?:^|[\s.;:])\(([a-zA-Z0-9]{1,3})\)(?=\s)|^\s*([a-z]|[ivx]{1,4})[.)](?=\s)/g;

function extractTargetFromBlock(
  block: IntelBlock,
  text: string,
): TargetRecord | undefined {
  const trimmed = squashWhitespace(text);
  if (!trimmed || isTocLeaderLine(trimmed)) return undefined;
  const isHeading = block.kind === 'heading';

  const kw = TARGET_KEYWORD_RE.exec(trimmed);
  if (kw) {
    const rest = (kw[4] ?? '').trim();
    const hasPunct = /^\s*(?:Article|ARTICLE|Section|SECTION|Clause|CLAUSE|Schedule|SCHEDULE|Exhibit|EXHIBIT|Annex|ANNEX|Annexe|ANNEXE|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(?:\d+(?:\.\d+)*|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\s*[(][a-zA-Z0-9]+[)])?\s*[:.\-\u2013\u2014]/.test(trimmed);
    const isShortTitle = rest === '' || /^[A-Z\u00C0-\u00DE]/.test(rest);
    if (isHeading || hasPunct || (isShortTitle && rest.length <= 120)) {
      const kind = normalizeKind(kw[1]!);
      const ids = makeTargetKey(kind, kw[2]!, kw[3]);
      return {
        key: ids.key,
        baseKey: ids.baseKey,
        kind,
        number: ids.number,
        display: `${kindDisplay(kind)} ${kw[2]!.trim()}${kw[3] ? `(${kw[3]})` : ''}`,
        blockIndex: block.index,
        page: block.page,
        titleFingerprint: titleFingerprintOf(rest),
      };
    }
  }

  const dec = TARGET_NUMERIC_RE.exec(trimmed);
  if (dec) {
    const ids = makeTargetKey('section', dec[1]!);
    return {
      key: ids.key,
      baseKey: ids.baseKey,
      kind: 'section',
      number: ids.number,
      display: `Section ${dec[1]!}`,
      bare: true,
      blockIndex: block.index,
      page: block.page,
      titleFingerprint: titleFingerprintOf(dec[2] ?? ''),
    };
  }

  if (isHeading || isNumberedTitle(trimmed)) {
    const simple = TARGET_SIMPLE_NUM_HEADING_RE.exec(trimmed);
    if (simple) {
      const ids = makeTargetKey('section', simple[1]!);
      return {
        key: ids.key,
        baseKey: ids.baseKey,
        kind: 'section',
        number: ids.number,
        display: `Section ${simple[1]!}`,
        bare: true,
        blockIndex: block.index,
        page: block.page,
        titleFingerprint: titleFingerprintOf(simple[2] ?? ''),
      };
    }
  }

  return undefined;
}

interface TargetInventory {
  targets: Map<string, TargetRecord>;
  baseTargets: Map<string, TargetRecord>;
  subclausesByBase: Map<string, Set<string>>;
  /** Every number or name a paragraph begins with, and the clauses above it ("7.1" means that there is a 7). */
  numbers: Set<string>;
}

const isClauseKind = (kind: RefKind): boolean => kind === 'section' || kind === 'clause' || kind === 'article';

/** The clause a reference points to. A clause without a word before its number answers to each of the three words. */
function targetOf(ref: ParsedRef, inv: TargetInventory): TargetRecord | undefined {
  const own = inv.targets.get(ref.key) ?? inv.baseTargets.get(ref.baseKey);
  if (own || !isClauseKind(ref.kind)) return own;
  const bare = inv.baseTargets.get(`section:${ref.number}`);
  return bare?.bare ? bare : undefined;
}

/** (a) and (b) are counted one way, (i) and (ii) another, (1) and (2) a third. */
const countedAs = (sub: string): string => (/^\d+$/.test(sub) ? 'number' : /^[ivx]+$/.test(sub) ? 'roman' : 'letter');

/** To call a reference broken is a serious thing to say, so any sign that its clause is there is enough. */
function clauseIsThere(ref: ParsedRef, inv: TargetInventory): boolean {
  return !!targetOf(ref, inv) || inv.numbers.has(ref.baseKey) || (isClauseKind(ref.kind) && inv.numbers.has(ref.number));
}
function subclauseIsThere(ref: ParsedRef, inv: TargetInventory): boolean {
  const sub = ref.subclause!.toLowerCase();
  const target = targetOf(ref, inv);
  return inv.targets.has(ref.key) || (!!target && (inv.subclausesByBase.get(target.baseKey)?.has(sub) ?? false));
}
/** Its sub-clause is missed only if it was there before, or if its clause has others that are counted the same way. */
function isMissing(ref: ParsedRef, orig: TargetInventory, mod: TargetInventory): boolean {
  if (!clauseIsThere(ref, mod)) return true;
  if (!ref.subclause || subclauseIsThere(ref, mod)) return false;
  const sub = ref.subclause.toLowerCase();
  const target = targetOf(ref, mod);
  const others = [...((target && mod.subclausesByBase.get(target.baseKey)) ?? [])];
  return subclauseIsThere(ref, orig) || others.some((other) => countedAs(other) === countedAs(sub));
}

function buildInventory(blocks: IntelBlock[], projections: BlockProjection[], side: 'orig' | 'mod'): TargetInventory {
  const targets = new Map<string, TargetRecord>();
  const baseTargets = new Map<string, TargetRecord>();
  const subclausesByBase = new Map<string, Set<string>>();
  const numbers = new Set<string>();
  const texts = versionTexts(projections, side);
  let currentBaseKey: string | undefined;

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i]!;
    if (block.kind === 'footnote' || block.kind === 'running') continue;
    const text = texts[i]!;
    if (!text.trim()) continue;

    const begins = leadingNumberOf(squashWhitespace(text));
    if (begins && !isTocLeaderLine(text)) {
      const parts = begins.split('.');
      parts.forEach((_, n) => {
        const above = parts.slice(0, n + 1).join('.').toLowerCase();
        numbers.add(above).add(above.replace(/[a-z]+$/, ''));
      });
    }
    const named = isTocLeaderLine(text) ? null : NAMED_PART_RE.exec(text);
    if (named) numbers.add(makeTargetKey(normalizeKind(named[1]!), named[2]!).baseKey);

    const target = extractTargetFromBlock(block, text);
    if (target) {
      targets.set(target.key, target);
      if (!baseTargets.has(target.baseKey)) {
        baseTargets.set(target.baseKey, target);
      }
      currentBaseKey = target.baseKey;
    }

    // Track inline sub-clauses like "(a) ..." under the active section/clause.
    if (currentBaseKey) {
      INLINE_SUBCLAUSE_RE.lastIndex = 0;
      let m: RegExpExecArray | null;
      while ((m = INLINE_SUBCLAUSE_RE.exec(text)) !== null) {
        let set = subclausesByBase.get(currentBaseKey);
        if (!set) {
          set = new Set<string>();
          subclausesByBase.set(currentBaseKey, set);
        }
        set.add((m[1] ?? m[2])!.toLowerCase());
      }
    }
  }

  return { targets, baseTargets, subclausesByBase, numbers };
}

// Reference scanner: captures single and compound internal references (including alphanumeric like 409A and "&").
const CANONICAL_ROMAN_RE = /^(?:M{0,3})(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$/;
const REF_ITEM_TOKEN = '(?:\\d+(?:\\.\\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\\d+)?(?:\\.\\d+)*)(?:\\([a-zA-Z0-9]{1,3}\\))?';
const REF_HEAD_RE = new RegExp(
  `\\b(Sections?|Articles?|Clauses?|Schedules?|Exhibits?|Annexes?|Appendices|Appendix|Attachments?)\\s+(\\d+(?:\\.\\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\\d+)?(?:\\.\\d+)*)(\\([a-zA-Z0-9]{1,3}\\))?((?:\\s*(?:,|&|and|or|et|ou|to|through)\\s+${REF_ITEM_TOKEN}\\b)*)`,
  'gi',
);

const REF_ITEM_RE = /(\d+(?:\.\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\(([a-zA-Z0-9]{1,3})\))?/g;

// Case-sensitive capitalized external name match so lowercase "of the above" / "of the agreement" aren't dropped.
const EXTERNAL_QUALIFIER_CAP_RE =
  /^\s*(?:of\s+the\s+(?!this\b)[A-Z][A-Za-z0-9.&'-]*|of\s+(?:the\s+)?(?:Internal\s+Revenue\s+Code|Code|Act|Statute|Regulation|Regulations|Directive|Treaty|Charter|Constitution|Credit\s+Agreement|Loan\s+Agreement|Indenture|Purchase\s+Agreement|Master\s+Agreement|Bylaws|By-Laws)|pursuant\s+to\s+the\s+[A-Z])/;
const EXTERNAL_QUALIFIER_LOWER_RE =
  /^\s*(?:of\s+the\s+(?:internal\s+revenue|securities|exchange|bankruptcy|tax|civil|criminal|federal|state|provincial|local|general\s+corporate|uniform\s+commercial)\b|du\s+(?:code|r[eè]glement|loi|statut|trait[eé]|contrat)|de\s+la\s+(?:loi|charte|constitution|directive))/i;

const FIGURE_AHEAD_RE = /^\s*(?:\([\w\s]+\)\s*)?(?:%|per\s?cent|(?:(?:calendar|clear|full|consecutive|business|working|banking)\s+)*(?:day|week|month|quarter|year|hour|minute)s?\b)/i;
/** With a capital only: "clauses 3 and 9 may be varied" speaks of no month. */
const MONTH_AHEAD_RE = /^\s*(?:January|February|March|April|May|June|July|August|September|October|November|December)\b/;

const LAW_WORD = '(?:Acts?|Code(?!\\s+of\\s+Conduct)|Regulations?|Directive|Rules|Order(?!\\s+Form)|Ordinance|Statute|Treaty|Convention|Constitution|GDPR|TFEU|TEU|TUPE|CCPA|HIPAA|ERISA|MAR)\\b';
/** A law named after the number: "section 1 of the Contracts (Rights of Third Parties) Act 1999". */
const LAW_OF_RE = new RegExp(`^\\s*of\\s+(?:the\\s+)?(?:(?:[A-Z][\\w&'\\u2019.-]*|\\([^)]{1,40}\\)|and|of|for|on|in|to),?\\s+){0,10}${LAW_WORD}`);
/** Or straight after it: "Article 28 GDPR", "section 172 Companies Act 2006". Clauses are not cited so, nor is "clause 12 and ...". */
const LAW_NEXT_RE = new RegExp(`^\\s*(?:[A-Z][\\w&'\\u2019.-]*\\s+){0,6}${LAW_WORD}`);

const INTERNAL_QUALIFIER_RE = /^\s*(?:of\s+this\s+(?:Agreement|Contract|Deed|Lease|Plan|Schedule|Exhibit|Annex|Amendment)|hereof|hereto|herein|above|below|du\s+pr[eé]sent\s+(?:Contrat|Accord))/i;

function isValidRefNumber(kind: RefKind, numToken: string): boolean {
  if (/^\d/.test(numToken)) return true;
  if (numToken.length === 1 && /^[A-Z]$/.test(numToken)) {
    // Allow single uppercase letters for Schedules/Exhibits/Annexes/Appendices/Attachments/Sections/Clauses
    return true;
  }
  if (/^[a-z]/.test(numToken)) {
    // Reject lowercase English words like "id", "civil", "in", "a" matched under the /i flag
    return false;
  }
  // Multi-letter uppercase tokens must be valid canonical Roman numerals (excludes "LLC", "ID", "CIVIL").
  if (kind === 'article' || kind === 'section' || kind === 'clause') {
    return CANONICAL_ROMAN_RE.test(numToken) && romanToInt(numToken) !== null;
  }
  return /^[A-Z](?:-\d+)?(?:\.\d+)*$/.test(numToken) || (CANONICAL_ROMAN_RE.test(numToken) && romanToInt(numToken) !== null);
}

function scanReferences(text: string): ParsedRef[] {
  if (!text || isTocLeaderLine(text)) return [];
  const refs: ParsedRef[] = [];

  REF_HEAD_RE.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = REF_HEAD_RE.exec(text)) !== null) {
    const keywordRaw = m[1]!;
    const kind = normalizeKind(keywordRaw);
    const matchEnd = m.index + m[0].length;
    // "Article 6(1)(f) of the GDPR": what follows the last bracket tells.
    const after = text.slice(matchEnd, matchEnd + 140).replace(/^(?:\s?\([a-zA-Z0-9]{1,4}\))+/, '');

    // Exclude external statute/agreement references, unless explicitly "of this Agreement" / "hereof".
    const isExternal = LAW_OF_RE.test(after) || (kind !== 'clause' && LAW_NEXT_RE.test(after)) || EXTERNAL_QUALIFIER_CAP_RE.test(after) || EXTERNAL_QUALIFIER_LOWER_RE.test(after);
    if (!INTERNAL_QUALIFIER_RE.test(after) && isExternal) {
      continue;
    }

    // Avoid treating a bare clause header at the start of a paragraph ("Section 7.3 Remedies")
    // as a self-reference.
    if (m.index === 0 && !/^(?:See|Subject|Pursuant|Except|Under|Per|In)\b/i.test(text)) {
      continue;
    }

    // Push the first number.
    const firstNum = m[2]!;
    const firstSub = m[3] ? m[3].slice(1, -1) : undefined;
    if (isValidRefNumber(kind, firstNum)) {
      const ids = makeTargetKey(kind, firstNum, firstSub);
      refs.push({
        kind,
        number: ids.number,
        subclause: firstSub,
        key: ids.key,
        baseKey: ids.baseKey,
        display: `${kindDisplay(kind)} ${firstNum}${firstSub ? `(${firstSub})` : ''}`,
        start: m.index,
        end: m.index + keywordRaw.length + 1 + firstNum.length + (m[3]?.length ?? 0),
      });
    }

    // Push additional numbers from compound lists ("Sections 4.1 and 4.2", "Schedules A, B and C").
    const tail = m[4] ?? '';
    if (tail.trim()) {
      const tailStart = matchEnd - tail.length;
      const isPlural = /s$/i.test(keywordRaw) || /es$/i.test(keywordRaw) || /ices$/i.test(keywordRaw);
      if (isPlural || /^\s*(?:,|&|and|or|et|ou)\s+(?:\d|[IVXLCDM]+\b|[A-Z]\b)/.test(tail)) {
        REF_ITEM_RE.lastIndex = 0;
        let item: RegExpExecArray | null;
        while ((item = REF_ITEM_RE.exec(tail)) !== null) {
          const itemNum = item[1]!;
          const itemSub = item[2];
          if (!isValidRefNumber(kind, itemNum)) continue;
          const itemEnd = item.index + item[0].length;
          // "clause 1 and 30 days after", "clause 2, 10 Business Days", "clause 3 and 5%": a figure, not a clause.
          const ahead = text.slice(tailStart + itemEnd);
          if (FIGURE_AHEAD_RE.test(ahead) || MONTH_AHEAD_RE.test(ahead) || /^(?:19|20)\d\d$/.test(itemNum)) break;
          if (itemEnd < tail.length && /[A-Za-z0-9]/.test(tail[itemEnd]!)) continue;
          const ids = makeTargetKey(kind, itemNum, itemSub);
          refs.push({
            kind,
            number: ids.number,
            subclause: itemSub,
            key: ids.key,
            baseKey: ids.baseKey,
            display: `${kindDisplay(kind)} ${itemNum}${itemSub ? `(${itemSub})` : ''}`,
            start: tailStart + item.index,
            end: tailStart + item.index + item[0].length,
          });
        }
      }
    }
  }

  return refs;
}

/**
 * Audit all internal cross-references, schedule/exhibit links, shifted/renumbered
 * clause traps, and optional Word `REF`/`NOTEREF`/`PAGEREF` field errors.
 */
export function auditCrossReferences(
  blocks: IntelBlock[],
  wordFieldRefs?: WordFieldRef[],
): CrossRefIssue[] {
  const projections = blocks.map(projectBlockText);
  const origInv = buildInventory(blocks, projections, 'orig');
  const modInv = buildInventory(blocks, projections, 'mod');

  // Detect shifted/renumbered targets in BOTH directions:
  //   (a) Deletion shift: old 7.4 disappeared and moved up into surviving 7.3
  //   (b) Insertion shift: new 3.2 inserted, pushing old 3.2 out to a new 3.3
  // The words of each reason are made for the reference: it may say "clause" where this list says "Section".
  const shiftedInfo = new Map<string, (word: (target: TargetRecord) => string) => string>();
  for (const [baseKey, modTarget] of modInv.baseTargets) {
    const origTarget = origInv.baseTargets.get(baseKey);
    if (!origTarget) continue;
    if (!origTarget.titleFingerprint || !modTarget.titleFingerprint) continue;
    if (origTarget.titleFingerprint === modTarget.titleFingerprint) continue;

    // (a) What disappeared old clause moved INTO `modTarget`?
    let movedFrom: TargetRecord | undefined;
    for (const [oldKey, oldRec] of origInv.baseTargets) {
      if (oldKey === baseKey || oldRec.kind !== modTarget.kind) continue;
      if (modInv.baseTargets.has(oldKey)) continue; // oldKey still exists — not a renumber
      if (oldRec.titleFingerprint && oldRec.titleFingerprint === modTarget.titleFingerprint) {
        movedFrom = oldRec;
        break;
      }
    }
    if (movedFrom) {
      const from = movedFrom;
      shiftedInfo.set(
        baseKey,
        (word) => `${word(from)} was renumbered to ${word(modTarget)} in this turn; confirm this reference still points to the intended clause.`,
      );
      continue;
    }

    // (b) Did `origTarget` move OUT to a newly created number in `modInv`?
    let movedTo: TargetRecord | undefined;
    for (const [newKey, newRec] of modInv.baseTargets) {
      if (newKey === baseKey || newRec.kind !== origTarget.kind) continue;
      if (origInv.baseTargets.has(newKey)) continue; // newKey already existed — not a renumber
      if (newRec.titleFingerprint && newRec.titleFingerprint === origTarget.titleFingerprint) {
        movedTo = newRec;
        break;
      }
    }
    if (movedTo) {
      const to = movedTo;
      shiftedInfo.set(
        baseKey,
        (word) => `Old ${word(origTarget)} was renumbered to ${word(to)} in this turn (new content now sits at ${word(modTarget)}); confirm this reference still points to the intended clause.`,
      );
    }
  }

  const issues: CrossRefIssue[] = [];
  const seenIssueKeys = new Set<string>();
  let nextId = 1;

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i]!;
    const proj = projections[i]!;
    const text = proj.modifiedText;
    if (!text) continue;

    const refs = scanReferences(text);
    for (const ref of refs) {
      const targetExists = !isMissing(ref, origInv, modInv);

      const dedupeKey = `${block.index}:${ref.key}`;
      if (seenIssueKeys.has(dedupeKey)) continue;

      if (!targetExists) {
        const existedInOrig = clauseIsThere(ref, origInv) && (!ref.subclause || !clauseIsThere(ref, modInv) || subclauseIsThere(ref, origInv));
        const reason = existedInOrig
          ? `${ref.display} was deleted in this turn.`
          : `No ${ref.display} was found in the modified document.`;

        seenIssueKeys.add(dedupeKey);
        issues.push({
          id: `xref-${nextId++}`,
          referenceText: ref.display,
          targetKey: ref.key,
          severity: 'error',
          reasonKind: 'broken',
          reason,
          clauseLabel: block.clauseLabel ?? 'Preamble',
          page: block.page,
          contextSnippet: buildContextSnippet(text, ref.start, ref.end, 140),
          jump: {
            stopId: firstChangedStopInRange(proj.modSpanRanges, ref.start, ref.end),
            blockIndex: block.index,
            page: block.page,
            highlightText: ref.display,
          },
        });
        continue;
      }

      // Check shifted/renumbered target warning. Skip references the lawyer already updated in this redline!
      const target = targetOf(ref, modInv);
      const shiftReason = target && shiftedInfo.get(target.baseKey);
      if (shiftReason && !overlapsChangedSpan(proj.modSpanRanges, ref.start, ref.end)) {
        seenIssueKeys.add(dedupeKey);
        issues.push({
          id: `xref-${nextId++}`,
          referenceText: ref.display,
          targetKey: ref.key,
          severity: 'warning',
          reasonKind: 'shifted',
          reason: shiftReason((one) => (one.bare ? `${kindDisplay(ref.kind)} ${one.display.slice('Section '.length)}` : one.display)),
          clauseLabel: block.clauseLabel ?? 'Preamble',
          page: block.page,
          contextSnippet: buildContextSnippet(text, ref.start, ref.end, 140),
          jump: {
            blockIndex: block.index,
            page: block.page,
            highlightText: ref.display,
          },
        });
      }
    }
  }

  // Merge Word REF / NOTEREF / PAGEREF field errors from modified `.docx`.
  if (wordFieldRefs && wordFieldRefs.length > 0) {
    const usedMatchBlocks = new Set<number>();
    for (const field of wordFieldRefs) {
      if (!field.missingTarget && !field.hasCachedError) continue;

      const needle = squashWhitespace(field.cachedText || field.contextText).toLowerCase();
      const ctxNeedle = squashWhitespace(field.contextText).toLowerCase().slice(0, 48);
      let matchedBlock: IntelBlock | undefined;
      if (needle || ctxNeedle) {
        const findMatch = (allowUsed: boolean): IntelBlock | undefined =>
          blocks.find((b, idx) => {
            if (!allowUsed && usedMatchBlocks.has(b.index)) return false;
            const mt = squashWhitespace(projections[idx]!.modifiedText).toLowerCase();
            if (ctxNeedle && mt.includes(ctxNeedle)) return true;
            if (field.hasCachedError && needle && mt.includes(needle)) return true;
            return false;
          });
        matchedBlock = findMatch(false) ?? findMatch(true);
        if (matchedBlock) usedMatchBlocks.add(matchedBlock.index);
      }

      const reason = field.missingTarget
        ? `Broken Word ${field.kind} field: bookmark "${field.targetName}" no longer exists.`
        : `Word ${field.kind} field shows cached error: "${field.cachedText}".`;

      issues.push({
        id: `xref-${nextId++}`,
        referenceText: field.cachedText || `${field.kind} ${field.targetName}`,
        targetKey: `field:${field.targetName || field.kind}`,
        severity: 'error',
        reasonKind: 'word_field_error',
        printsError: field.hasCachedError,
        reason,
        clauseLabel:
          matchedBlock?.clauseLabel ??
          (field.part === 'body' ? 'Document body' : field.part === 'footnote' ? 'Footnotes' : 'Endnotes'),
        page: matchedBlock?.page ?? 1,
        contextSnippet: field.contextText.slice(0, 140),
        jump: {
          blockIndex: matchedBlock?.index ?? -1,
          page: matchedBlock?.page ?? 1,
          highlightText: field.cachedText || undefined,
        },
      });
    }
  }

  // Errors first, then warnings, keeping document reading order within each group.
  issues.sort((a, b) => {
    if (a.severity !== b.severity) return a.severity === 'error' ? -1 : 1;
    if (a.page !== b.page) return a.page - b.page;
    return a.jump.blockIndex - b.jump.blockIndex;
  });

  return issues;
}
