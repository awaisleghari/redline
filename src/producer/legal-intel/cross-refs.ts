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
  normalizeLegalText,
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
  /** The schedule that it is in: paragraph 3 of a schedule is not clause 3. */
  part?: string;
  /** "(b)" under a clause. */
  item?: boolean;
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
const NAMED_PART_RE = /^\s*\[?((?:[Aa]rticle|[Ss]ection|[Cc]lause|[Ss]chedule|[Ee]xhibit|[Aa]nnexe?|[Aa]ppendix|[Aa]ttachment)|ARTICLE|SECTION|CLAUSE|SCHEDULE|EXHIBIT|ANNEXE?|APPENDIX|ATTACHMENT)\s+(\d+(?:\.\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?!\w)(?!\s+[a-z])/;

const TARGET_KEYWORD_RE =
  /^\s*(Article|ARTICLE|Section|SECTION|Clause|CLAUSE|Schedule|SCHEDULE|Exhibit|EXHIBIT|Annex|ANNEX|Annexe|ANNEXE|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(\d+(?:\.\d+)*|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\s*[(]([a-zA-Z0-9]+)[)])?(?:\s*[:.\-\u2013\u2014]?\s*(.*))?$/;

const TARGET_NUMERIC_RE = /^\s*(\d+[A-Z]?(?:\.\d+[A-Z]?){1,4})\.?(?:\s+(.*)|\s*)$/;
const TARGET_SIMPLE_NUM_HEADING_RE = /^\s*(\d{1,3}[A-Z]?)(?:\.\s+|\s+(?=[[A-Z\u00C0-\u00DE]))(.*)$/;
// "(a) ", and at the start of a paragraph also "a) " and "a. ".
const INLINE_SUBCLAUSE_RE = /(?:^|[\s.;:])\(([a-zA-Z0-9]{1,3})\)(?=\s)|^\s*([a-z]|[ivx]{1,4})[.)](?=\s)/g;

function extractTargetFromBlock(
  block: IntelBlock,
  text: string,
  opens: boolean,
): TargetRecord | undefined {
  const trimmed = squashWhitespace(text);
  if (!trimmed || isTocLeaderLine(trimmed)) return undefined;
  const isHeading = block.kind === 'heading';

  const kw = TARGET_KEYWORD_RE.exec(trimmed);
  if (kw) {
    const rest = (kw[4] ?? '').trim();
    const hasPunct = /^\s*(?:Article|ARTICLE|Section|SECTION|Clause|CLAUSE|Schedule|SCHEDULE|Exhibit|EXHIBIT|Annex|ANNEX|Annexe|ANNEXE|Appendix|APPENDIX|Attachment|ATTACHMENT)\s+(?:\d+(?:\.\d+)*|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\s*[(][a-zA-Z0-9]+[)])?\s*[:.\-\u2013\u2014](?!\d)/.test(trimmed);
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

  if (isHeading || opens || (!block.opens && isNumberedTitle(trimmed))) {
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
  /** Every clause and schedule by its name, and by the schedule that it stands in. */
  targets: Map<string, TargetRecord>;
  /** "(b)" under its clause. `null` where that cannot be told: two of them, or one inside a paragraph. */
  items: Map<string, TargetRecord | null>;
  /** The clause or the item that a paragraph begins with. */
  byBlock: Map<number, TargetRecord>;
  /** What stands under each clause, as (a), a) or a. */
  subclauses: Map<string, Set<string>>;
  /** Every number or name a paragraph begins with, and the clauses above it ("7.1" means that there is a 7). */
  numbers: Set<string>;
}

const isClauseKind = (kind: RefKind): boolean => kind === 'section' || kind === 'clause' || kind === 'article';
const scoped = (part: string | undefined, key: string): string => `${(part ?? '').toLowerCase()}#${key}`;
const scopedKey = (one: TargetRecord): string => scoped(one.part, one.key);

/**
 * The clause a reference points to: in the body of the contract, or else in the schedule where the reference stands.
 * A clause without a word before its number answers to "clause", "section" and "article".
 */
function targetOf(ref: ParsedRef, inv: TargetInventory, part: string | undefined): TargetRecord | undefined {
  for (const where of part ? [undefined, part] : [undefined]) {
    const own = (ref.subclause && inv.targets.get(scoped(where, ref.key))) || inv.targets.get(scoped(where, ref.baseKey));
    if (own) return own;
    const bare = isClauseKind(ref.kind) ? inv.targets.get(scoped(where, `section:${ref.number}`)) : undefined;
    if (bare?.bare) return bare;
  }
  return undefined;
}

/** (a) and (b) are counted one way, (i) and (ii) another, (1) and (2) a third. */
const countedAs = (sub: string): string => (/^\d+$/.test(sub) ? 'number' : /^[ivx]+$/.test(sub) ? 'roman' : 'letter');

/** To call a reference broken is a serious thing to say, so any sign that its clause is there is enough. */
function hasSign(ref: ParsedRef, inv: TargetInventory): boolean {
  if (inv.numbers.has(ref.baseKey)) return true;
  if (!isClauseKind(ref.kind)) return false;
  // "clause 5.10e" is how some write 5.10(e).
  const above = /^\w+ (\d+(?:\.\d+)*)[a-z]$/.exec(ref.display)?.[1];
  return inv.numbers.has(ref.number.toLowerCase()) || (!!above && inv.numbers.has(above));
}

function buildInventory(blocks: IntelBlock[], projections: BlockProjection[], side: 'orig' | 'mod'): TargetInventory {
  const inv: TargetInventory = { targets: new Map(), items: new Map(), byBlock: new Map(), subclauses: new Map(), numbers: new Set() };
  const texts = versionTexts(projections, side);
  let current: TargetRecord | undefined;

  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i]!;
    if (block.kind === 'footnote' || block.kind === 'running' || block.kind === 'contents') continue;
    const text = texts[i]!;
    if (!text.trim()) continue;

    // A contract in two languages has its clauses in the cells of a table. "Clause 5" alone in a cell is a reference.
    const cells = block.kind === 'table_row' ? text.split(' | ').map((cell) => cell.trim()) : [text];
    for (const cell of isTocLeaderLine(text) ? [] : cells) {
      const begins = leadingNumberOf(squashWhitespace(cell));
      const named = NAMED_PART_RE.exec(cell);
      if (named && (cells.length === 1 || cell.length > named[0].length)) inv.numbers.add(makeTargetKey(normalizeKind(named[1]!), named[2]!).baseKey);
      if (!begins) continue;
      const parts = begins.split('.');
      parts.forEach((_, n) => {
        const above = parts.slice(0, n + 1).join('.').toLowerCase();
        inv.numbers.add(above).add(above.replace(/[a-z]+$/, ''));
      });
    }

    const target = extractTargetFromBlock(block, text, block.opens?.[side] ?? false);
    if (target) {
      if (isClauseKind(target.kind)) target.part = block.part;
      const key = scopedKey(target);
      if (!inv.targets.has(key)) {
        inv.targets.set(key, target);
        inv.byBlock.set(block.index, target);
      }
      // "Section 7.3(a) Notices" shows that there is a 7.3.
      if (target.key !== target.baseKey && !inv.targets.has(scoped(target.part, target.baseKey))) inv.targets.set(scoped(target.part, target.baseKey), target);
      current = target;
    }
    if (!current) continue;

    // "(a) ..." under the clause that it belongs to.
    const under = scoped(current.part, current.baseKey);
    INLINE_SUBCLAUSE_RE.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = INLINE_SUBCLAUSE_RE.exec(text)) !== null) {
      const sub = (m[1] ?? m[2])!.toLowerCase();
      const seen = inv.subclauses.get(under) ?? new Set<string>();
      inv.subclauses.set(under, seen.add(sub));
      const key = `${under}(${sub})`;
      const begins = !target && !text.slice(0, m.index).trim();
      if (inv.items.has(key) || !begins) {
        inv.items.set(key, null);
        continue;
      }
      const item: TargetRecord = { ...current, key: `${current.baseKey}(${sub})`, display: `${current.display.replace(/\([^)]*\)$/, '')}(${sub})`, blockIndex: block.index, page: block.page, titleFingerprint: '', item: true };
      inv.items.set(key, item);
      inv.byBlock.set(block.index, item);
    }
  }
  return inv;
}

/** The name and number that a clause or an item begins with. */
const HEAD_RE = /^\s*\[?(?:(?:article|section|clause|schedule|exhibit|annexe?|appendix|attachment)\s+[\w.-]+(?:\([^)]*\))*[.:]*|\d+[A-Z]?(?:\.\d+[A-Z]?)*[.)]*(?=\s|$)|\(?[a-zA-Z0-9]{1,4}[.)])/i;

/**
 * How much of its original wording a paragraph had, and how much of that is still in it. Words such as "the" and "of"
 * hardly count, and the name and number of a clause do not: "Section 2." stays where it is when another clause moves up.
 */
function wording(block: IntelBlock, opens: boolean): { had: number; kept: number } {
  const spans = block.spans.filter((span) => !span.isAutoNumber && !span.isOldNumber && span.op !== 'insert' && span.op !== 'move_to');
  let left = opens && !block.spans.some((span) => span.isAutoNumber || span.isOldNumber) ? (HEAD_RE.exec(spans.map((span) => span.text).join(''))?.[0].length ?? 0) : 0;
  let had = 0;
  let kept = 0;
  for (const span of spans) {
    for (const [word] of span.text.slice(left).matchAll(/[\p{L}\p{N}]+/gu)) {
      const weight = word.length > 3 ? word.length : word.length / 10;
      had += weight;
      if (span.op === 'equal') kept += weight;
    }
    left = Math.max(0, left - span.text.length);
  }
  return { had, kept };
}

/** A schedule holds articles, an article holds clauses, and clause 2 holds 2.1. */
const levelOf = (one: TargetRecord): number => (one.kind === 'article' ? 1 : isClauseKind(one.kind) ? Math.min(6, 1 + one.number.split('.').length) : 0);

/** Where a clause of the original is now: its new place, a clause that took it in, or `lost` if its words are there without a number. */
type Now = { at?: TargetRecord; into?: TargetRecord; lost?: true };

/**
 * Follows every clause and item of the original into the new version, by its words. The redline pairs the paragraphs of
 * the two versions, so a clause is where its words are, whatever its number, and it was deleted if none are left.
 */
function followAll(blocks: IntelBlock[], projections: BlockProjection[], orig: TargetInventory, mod: TargetInventory): Map<TargetRecord, Now> {
  const at = new Map(blocks.map((block, i) => [block.index, i]));
  const words = blocks.map((block) => wording(block, orig.byBlock.has(block.index)));
  const result = new Map<TargetRecord, Now>();
  const claimed = new Set<TargetRecord>();
  const all = [...orig.byBlock.values()];
  const clauses = all.filter((one) => !one.item);

  // The clause of the new version that each paragraph is in, for each level.
  const inside: (TargetRecord | undefined)[][] = Array.from({ length: 7 }, () => []);
  const open: (TargetRecord | undefined)[] = [];
  blocks.forEach((block, i) => {
    const one = mod.byBlock.get(block.index);
    if (one && !one.item) {
      open.length = levelOf(one);
      open[levelOf(one)] = one;
    }
    inside.forEach((places, level) => (places[i] = open[level]));
  });

  // Its own paragraph is still there.
  for (const one of all) {
    const { had, kept } = words[at.get(one.blockIndex)!]!;
    if (!kept || kept * 3 < had) continue;
    const now = mod.byBlock.get(one.blockIndex);
    if (!now) continue;
    result.set(one, { at: now });
    claimed.add(now);
  }

  // Its title is not, but the text under it may be.
  clauses.forEach((one, n) => {
    if (result.has(one)) return;
    const level = levelOf(one);
    const next = clauses.slice(n + 1).find((other) => levelOf(other) <= level);
    let had = 0;
    let own = 0; // Of the words before the next clause of any level.
    const kept = new Map<TargetRecord | undefined, number>();
    for (let i = at.get(one.blockIndex)!; i < (next ? at.get(next.blockIndex)! : blocks.length); i++) {
      if (blocks[i]!.kind === 'running' || blocks[i]!.kind === 'footnote') continue;
      had += words[i]!.had;
      if (!clauses[n + 1] || i < at.get(clauses[n + 1]!.blockIndex)!) own += words[i]!.kept;
      if (words[i]!.kept) kept.set(inside[level]![i], (kept.get(inside[level]![i]) ?? 0) + words[i]!.kept);
    }
    const same = mod.byBlock.get(one.blockIndex);
    const [most, amount] = [...kept].sort((a, b) => b[1] - a[1])[0] ?? [undefined, 0];
    // Redrafted where it stood (or a bare "Schedule 3", with no words to go by), or gone over to another number.
    if (same && !same.item && !claimed.has(same) && (kept.get(same) ?? 0) * 5 >= had) result.set(one, { at: same });
    else if (amount * 3 >= had && had > 0) {
      // The clauses that stood under a title which went are not its text.
      if (most && !claimed.has(most)) result.set(one, { at: most });
      else if (own * 3 >= had) result.set(one, most ? { into: most } : { lost: true });
    }
    const now = result.get(one)?.at;
    if (now) claimed.add(now);
  });
  for (const one of all) {
    const { had, kept } = words[at.get(one.blockIndex)!]!;
    const same = mod.byBlock.get(one.blockIndex);
    if (!one.item || result.has(one)) continue;
    if (!same && kept && kept * 3 >= had) result.set(one, { lost: true });
    if (!same || claimed.has(same) || kept * 5 < had) continue;
    result.set(one, { at: same });
    claimed.add(same);
  }

  // Taken out in one place and put in at another: known by a title, or by its whole text, that stands once in each version.
  const once = (inv: TargetInventory, side: 'orig' | 'mod', name: (one: TargetRecord, text: string) => string): Map<string, TargetRecord | null> => {
    const found = new Map<string, TargetRecord | null>();
    for (const one of inv.byBlock.values()) {
      const proj = projections[at.get(one.blockIndex)!]!;
      const key = name(one, squashWhitespace((side === 'orig' ? proj.originalText : proj.modifiedText).replace(HEAD_RE, '')).toLowerCase());
      if (key) found.set(key, found.has(key) ? null : one);
    }
    return found;
  };
  const byTitle = (one: TargetRecord): string => (one.titleFingerprint && !one.item ? scoped(one.part, `${one.kind}|${one.titleFingerprint}`) : '');
  const byText = (_: TargetRecord, text: string): string => (text.length >= 20 ? text : '');
  for (const name of [byText, byTitle]) {
    const now = once(mod, 'mod', name);
    for (const [key, one] of once(orig, 'orig', name)) {
      const found = one && !result.has(one) ? now.get(key) : undefined;
      if (!found || claimed.has(found)) continue;
      result.set(one!, { at: found });
      claimed.add(found);
    }
  }
  return result;
}

/** Was this reference typed or altered in this revision? */
function isTyped(block: IntelBlock, start: number, end: number): boolean {
  let at = 0;
  for (const span of block.spans) {
    if (span.isOldNumber) continue;
    const text = normalizeLegalText(span.text);
    if (span.op === 'delete' || span.op === 'move_from') {
      // "clause 19" made "clause 9", and "clause 7.1" made "clause 7".
      if ((at > start && at < end) || (at === end && /^(?:\w|\.\d|\()/.test(text))) return true;
      continue;
    }
    if (span.op === 'insert' && text && at < end && at + text.length > start) return true;
    at += text.length;
  }
  return false;
}

// Reference scanner: captures single and compound internal references (including alphanumeric like 409A and "&").
const CANONICAL_ROMAN_RE = /^(?:M{0,3})(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$/;
const REF_ITEM_TOKEN = '(?:\\d+(?:\\.\\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\\d+)?(?:\\.\\d+)*)(?:\\([a-zA-Z0-9]{1,3}\\))?';
const REF_HEAD_RE = new RegExp(
  `\\b(Sections?|Articles?|Clauses?|Schedules?|Exhibits?|Annexes?|Appendices|Appendix|Attachments?)\\s+(\\d+(?:\\.\\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\\d+)?(?:\\.\\d+)*)(?![A-Za-z0-9])(\\([a-zA-Z0-9]{1,3}\\))?((?:\\s*(?:,|&|and|or|et|ou|to|through)\\s+${REF_ITEM_TOKEN}\\b)*)`,
  'gi',
);

const REF_ITEM_RE = /(\d+(?:\.\d+)*[A-Za-z]?|[IVXLCDM]+|[A-Z](?:-\d+)?(?:\.\d+)*)(?:\(([a-zA-Z0-9]{1,3})\))?/g;

// Case-sensitive capitalized external name match so lowercase "of the above" / "of the agreement" aren't dropped.
const EXTERNAL_QUALIFIER_CAP_RE =
  /^\s*(?:of\s+the\s+(?!this\b)(?!Agreement\b(?!\s+(?:dated|between|made|for|on)\b))[A-Z][A-Za-z0-9.&'-]*|of\s+(?:the\s+)?(?:Internal\s+Revenue\s+Code|Code|Act|Statute|Regulation|Regulations|Directive|Treaty|Charter|Constitution|Credit\s+Agreement|Loan\s+Agreement|Indenture|Purchase\s+Agreement|Master\s+Agreement|Bylaws|By-Laws)|pursuant\s+to\s+the\s+[A-Z])/;
const EXTERNAL_QUALIFIER_LOWER_RE =
  /^\s*(?:of\s+the\s+(?:internal\s+revenue|securities|exchange|bankruptcy|tax|civil|criminal|federal|state|provincial|local|general\s+corporate|uniform\s+commercial)\b|du\s+(?:code|r[eè]glement|loi|statut|trait[eé]|contrat)|de\s+la\s+(?:loi|charte|constitution|directive))/i;

const FIGURE_AHEAD_RE = /^\s*(?:\([\w\s]+\)\s*)?(?:%|per\s?cent|(?:(?:calendar|clear|full|consecutive|business|working|banking)\s+)*(?:day|week|month|quarter|year|hour|minute)s?\b)/i;
/** With a capital only: "clauses 3 and 9 may be varied" speaks of no month. */
const MONTH_AHEAD_RE = /^\s*(?:January|February|March|April|May|June|July|August|September|October|November|December)\b/;

const LAW_WORD = '(?:Acts?|Code(?!\\s+of\\s+Conduct)|Regulations?|Directive|Rules|Order(?!\\s+Form)|Ordinance|Statute|Treaty|Convention|Constitution|GDPR|TFEU|TEU|TUPE|CCPA|HIPAA|ERISA|MAR)\\b';
/** A law named after the number: "section 1 of the Contracts (Rights of Third Parties) Act 1999". */
const LAW_OF_RE = new RegExp(`^\\s*(?:of|to|in)\\s+(?:the\\s+|that\\s+)?(?:(?:[A-Z][\\w&'\\u2019.-]*|\\([^)]{1,40}\\)|and|of|for|on|in|to),?\\s+){0,10}${LAW_WORD}`);
/** Or straight after it: "Article 28 GDPR", "section 172 Companies Act 2006". Clauses are not cited so, nor is "clause 12 and ...". */
const LAW_NEXT_RE = new RegExp(`^\\s*(?:[A-Z][\\w&'\\u2019.-]*\\s+){0,6}${LAW_WORD}`);

/** "42 U.S.C. Section 201", "Code Section 409A": the law stands before the number. */
const LAW_BEFORE_RE = /(?:\bU\.?\s?S\.?\s?C\.?|\bC\.?F\.?R\.?|\bCode|\bAct(?:\s+\d{4})?)\s*$/;
/** "section 146 or section 147 of the Law of Property Act": the law after the last one is the law of them all. */
const NEXT_REFERENCE_RE = /^\s*(?:,|and|or|and\/or)\s+(?:sections?|articles?|regulations?|schedules?|paragraphs?)\s+[\w.]+(?:\s?\([a-zA-Z0-9]{1,4}\))*/i;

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
    let after = text.slice(matchEnd, matchEnd + 240).replace(/^(?:\s?\([a-zA-Z0-9]{1,4}\))+/, '');
    while (kind !== 'clause' && NEXT_REFERENCE_RE.test(after)) after = after.replace(NEXT_REFERENCE_RE, '');
    const before = text.slice(Math.max(0, m.index - 24), m.index);

    // Exclude external statute/agreement references, unless explicitly "of this Agreement" / "hereof".
    const isExternal = LAW_BEFORE_RE.test(before) || LAW_OF_RE.test(after) || (kind !== 'clause' && LAW_NEXT_RE.test(after)) || EXTERNAL_QUALIFIER_CAP_RE.test(after) || EXTERNAL_QUALIFIER_LOWER_RE.test(after);
    if (!INTERNAL_QUALIFIER_RE.test(after) && isExternal) {
      continue;
    }

    // Avoid treating a bare clause header at the start of a paragraph ("Section 7.3 Remedies")
    // as a self-reference. "Clauses 6 and 7 shall survive" and "Clause 6 applies" are sentences.
    const isSentence = /s$/i.test(keywordRaw) || /^(?:\s?\([a-zA-Z0-9]{1,4}\))*\s+(?:shall|will|may|must|does|is|applies|survives|of|to|and|or)\b/.test(text.slice(matchEnd - (m[4] ?? '').length));
    if (!isSentence && /(?:^|\|)\s*\[?\s*$/.test(text.slice(0, m.index)) && !/^(?:See|Subject|Pursuant|Except|Under|Per|In)\b/i.test(text)) {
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
  const orig = buildInventory(blocks, projections, 'orig');
  const mod = buildInventory(blocks, projections, 'mod');
  const followed = followAll(blocks, projections, orig, mod);
  const follow = (one: TargetRecord): Now => followed.get(one) ?? {};
  /** The other way: what a clause of the new version was before. */
  const origins = new Map<string, TargetRecord>();
  for (const [one, { at }] of followed) if (at) origins.set(scopedKey(at), one);
  /** "Clause 3" where only 3.1 and 3.2 have a number: it is where they are. */
  const followAbove = (ref: ParsedRef): string | undefined => {
    const places = new Set<string>();
    for (const one of orig.targets.values()) {
      if (one.part || !one.bare || !one.number.startsWith(`${ref.number}.`)) continue;
      const now = follow(one).at;
      if (now) places.add(now.number.split('.').slice(0, ref.number.split('.').length).join('.'));
    }
    return places.size === 1 ? [...places][0] : undefined;
  };

  /** What this revision did to the clause that a reference names, or nothing if it is there as before. */
  const judge = (named: ParsedRef, part: string | undefined, typed: boolean): Pick<CrossRefIssue, 'severity' | 'reasonKind' | 'reason' | 'unfoundBefore'> | undefined => {
    // "Clause 14.2c" is how some write 14.2(c).
    const short = /^(\d+(?:\.\d+)+)([a-z])$/.exec(named.number);
    const ref = short && !named.subclause && !targetOf(named, orig, part) && !targetOf(named, mod, part) ? { ...named, ...makeTargetKey(named.kind, short[1]!, short[2]), subclause: short[2] } : named;
    // The reference may say "clause" where the list says "Section".
    const word = (one: TargetRecord): string => (one.bare ? `${kindDisplay(ref.kind)} ${one.display.slice('Section '.length)}` : one.display);
    const sure = '; confirm this reference still points to the intended clause.';
    const moved = (from: string, to: string, taken: boolean): ReturnType<typeof judge> => ({ severity: 'warning', reasonKind: 'shifted', reason: `Old ${from} was renumbered to ${to} in this turn${taken ? ` (new content now sits at ${from})` : ''}${sure}` });
    const deleted: ReturnType<typeof judge> = { severity: 'error', reasonKind: 'broken', reason: `${ref.display} was deleted in this turn.` };
    const unfound: ReturnType<typeof judge> = { severity: 'error', reasonKind: 'broken', reason: `No ${ref.display} was found in the modified document.`, unfoundBefore: typed ? undefined : true };

    const sub = ref.subclause?.toLowerCase();
    const itemOf = (inv: TargetInventory, base: TargetRecord | undefined): TargetRecord | null | undefined => (sub && base && base.key === base.baseKey ? inv.items.get(`${scoped(base.part, base.baseKey)}(${sub})`) : undefined);
    const has = (inv: TargetInventory, base: TargetRecord | undefined): boolean => !!sub && !!base && (base.key === ref.key || (inv.subclauses.get(scoped(base.part, base.baseKey))?.has(sub) ?? false));

    const modBase = targetOf(ref, mod, part);
    const there = !!modBase || hasSign(ref, mod);
    const subThere = !sub || !modBase || has(mod, modBase);
    // Whoever typed it in this revision meant the clause that has the number now.
    if (typed && there && subThere) return undefined;

    const origBase = targetOf(ref, orig, part);
    const origItem = itemOf(orig, origBase);
    const before = origItem ?? origBase;
    if (before && !(sub && !origItem && typed)) {
      const now = follow(before);
      const other = origItem ? itemOf(mod, modBase) : modBase;
      const here = other?.part === before.part ? other : undefined;
      if (now.at && scopedKey(now.at) !== scopedKey(before)) return moved(word(before), word(now.at), !!here);
      if (now.into) return { severity: 'warning', reasonKind: 'shifted', reason: `The text of old ${word(before)} now stands in ${word(now.into)}${sure}` };
      if (!now.at) {
        const stands = origItem ? has(mod, modBase) : !!here;
        if (now.lost) return stands ? undefined : { ...unfound!, unfoundBefore: undefined };
        if (!stands) return deleted;
        // It went, and another clause has its number.
        const was = here && origins.get(scopedKey(here));
        if (here && !was) return { severity: 'warning', reasonKind: 'shifted', reason: `Old ${word(before)} was deleted in this turn, and a new ${word(here)} stands in its place${sure}` };
        if (was && scopedKey(was) !== scopedKey(here!)) return { severity: 'warning', reasonKind: 'shifted', reason: `Old ${word(before)} was deleted in this turn, and old ${word(was)} was renumbered to ${word(here!)}${sure}` };
        if (origItem) return undefined;
      }
    } else if (!before && !there) {
      if (!hasSign(ref, orig)) return unfound;
      const now = followAbove(ref);
      return now ? moved(ref.display, `${kindDisplay(ref.kind)} ${now}`, false) : deleted;
    } else if (!before && isClauseKind(ref.kind) && !modBase) {
      const now = followAbove(ref);
      if (now && now !== ref.number) return moved(ref.display, `${kindDisplay(ref.kind)} ${now}`, true);
    }
    if (!there) return unfound;
    if (subThere) return undefined;
    // Its clause is there. The sub-clause is missed only if it was there before, or if others are counted the same way.
    if (has(orig, origBase)) return deleted;
    const others = [...(mod.subclauses.get(scoped(modBase!.part, modBase!.baseKey)) ?? [])];
    return others.some((other) => countedAs(other) === countedAs(sub!)) ? unfound : undefined;
  };

  const issues: CrossRefIssue[] = [];
  let nextId = 1;
  blocks.forEach((block, i) => {
    const proj = projections[i]!;
    const text = proj.modifiedText;
    if (!text || block.kind === 'contents') return;
    const seen = new Set<string>();
    for (const ref of scanReferences(text)) {
      if (seen.has(ref.key)) continue;
      const typed = isTyped(block, ref.start, ref.end);
      const found = judge(ref, block.part, typed);
      if (!found) continue;
      seen.add(ref.key);
      issues.push({
        id: `xref-${nextId++}`,
        referenceText: ref.display,
        targetKey: ref.key,
        ...found,
        clauseLabel: block.clauseLabel ?? 'Preamble',
        page: block.page,
        contextSnippet: buildContextSnippet(text, ref.start, ref.end, 140),
        jump: { stopId: firstChangedStopInRange(proj.modSpanRanges, ref.start, ref.end), blockIndex: block.index, page: block.page, highlightText: ref.display },
      });
    }
  });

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
