/**
 * Producer: turn the tracked-changes Word file into a static redline, in which
 * every change is ordinary text carrying fixed formatting (the style spec in
 * PLAN.md) and no tracked changes remain.
 *
 *   inserted   blue (0000FF), double underline
 *   deleted    red (FF0000), strikethrough
 *   moved from green (008000), double strikethrough
 *   moved to   green (008000), double underline
 *
 * This file is Producer code. The Checker verifies its result independently
 * and shares nothing with it beyond `src/common/`.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';
import { BIT, isWord, kid, kids, linkKey, paragraphsInCountingOrder, shownText, unitsOf, type LinkResolver, type OriginalInfo, type StyleSheet } from './original-reader';
import { runPrints, settleParagraphMarks } from './paragraph-marks';
import { LAYOUT_NOTE_STYLE, mergeRelinkedWords, noteLayoutChanges } from './same-words';

const W = NS.w;

/** Shading that marks unchanged text whose formatting changed. */
export const FORMAT_CHANGE_FILL = 'FFF2CC';
/** The namespace of equations (Office Math). */
const MATH = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
/** The least fixed height, in twentieths of a point, of a line that shows a paragraph break note in full. */
const NOTE_ROOM = 240;
/** Character style of the old clause number typed in front of a removed paragraph. */
export const OLD_NUMBER_STYLE = 'RedlineOldNumber';
/**
 * Character style of the note that the static redline prints at the end of a paragraph whose mark came or went
 * with no word changed (a clause divided in two, two joined, an empty line added or removed). A paragraph mark is
 * not printed, so such a change would otherwise show nothing at all. The style states the note's whole look
 * (cover-page.ts); the Checker recognises the note by it.
 */
export const PARAGRAPH_SIGN_STYLE = 'RedlineParagraphSign';
export const PARAGRAPH_SIGN = '¶';

export type ChangeKind = 'inserted' | 'deleted' | 'movedFrom' | 'movedTo';

/**
 * What the note says, for each change of a paragraph mark. A change that consists of paragraph marks alone is a
 * change of layout, not of words (owner's decision, 2026-12-08): it is said in words on the shading of a
 * formatting change, and nothing about it is dressed as an insertion or a deletion.
 */
export const BREAK_NOTE = {
  inserted: `${PARAGRAPH_SIGN} break added`,
  deleted: `${PARAGRAPH_SIGN} break removed`,
} as const;
/** Markers between two paragraphs that hold no content: they do not keep the paragraphs apart. */
/**
 * What the note says where a whole table row came or went and holds no words that would show it (an empty row of
 * a form, a row that holds only a clause number): once, in the row's first cell, in place of one note in every
 * cell (found on real contracts: a row of ten empty cells printed the paragraph note ten times).
 */
export const ROW_NOTE: Partial<Record<ChangeKind, string>> = {
  inserted: `${PARAGRAPH_SIGN} table row added`,
  deleted: `${PARAGRAPH_SIGN} table row removed`,
};

const BETWEEN_PARAGRAPHS = /^(bookmarkStart|bookmarkEnd|proofErr|permStart|permEnd|commentRangeStart|commentRangeEnd|move(From|To)Range(Start|End))$/;

export interface ChangeCounts {
  insertions: number;
  deletions: number;
  /** Counted once per block moved away from its original place. */
  moves: number;
  /** Unbroken stretches of unchanged text whose formatting changed. */
  formattingChanges: number;
}

/** What the conversion needs from the original document and the tracked file's styles. */
export interface OriginalContext {
  info: OriginalInfo;
  /** Styles of the tracked-changes file (the formatting the text has now). */
  styles: StyleSheet;
  /** Whether the part being converted is the main document (old clause numbers are shown there). */
  isMain: boolean;
  /** Where the links of the part being converted point (its relationships). */
  linkTarget?: LinkResolver;
}

/** The formatting that marks each kind of change. */
export const CHANGE_STYLE: Record<ChangeKind, { color: string; underline?: 'double'; strike?: 'single' | 'double' }> = {
  inserted: { color: '0000FF', underline: 'double' },
  deleted: { color: 'FF0000', strike: 'single' },
  movedFrom: { color: '008000', strike: 'double' },
  movedTo: { color: '008000', underline: 'double' },
};

const WRAPPER_KIND: Record<string, ChangeKind> = { ins: 'inserted', del: 'deleted', moveFrom: 'movedFrom', moveTo: 'movedTo' };

/** Records of a change to properties (formatting, numbering, table shape). Removed: the new state is kept. */
export const PROPERTY_CHANGE_RECORDS = new Set(['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'tcPrChange', 'trPrChange', 'tblGridChange', 'numberingChange']);
/** Zero-width markers that only make sense alongside tracked changes. Removed. */
const RANGE_MARKERS = new Set(['moveFromRangeStart', 'moveFromRangeEnd', 'moveToRangeStart', 'moveToRangeEnd', 'customXmlInsRangeStart', 'customXmlInsRangeEnd', 'customXmlDelRangeStart', 'customXmlDelRangeEnd', 'customXmlMoveFromRangeStart', 'customXmlMoveFromRangeEnd', 'customXmlMoveToRangeStart', 'customXmlMoveToRangeEnd']);
/** Property containers in which w:ins / w:del etc. are flags on the owner, not wrappers round content. */
const FLAG_PARENTS = new Set(['rPr', 'trPr', 'tcPr', 'numPr', 'tblPrEx']);
const CELL_FLAGS = new Set(['cellIns', 'cellDel', 'cellMerge']);

/** Run properties in the order Word's schema lists them, so that added ones land in a valid position. */
const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
/** Paragraph properties that must come after w:rPr inside w:pPr. */
const PPR_AFTER_RPR = new Set(['sectPr', 'pPrChange']);

const isW = (node: Node | null | undefined, name?: string): node is Element =>
  !!node && node.nodeType === 1 && (node as Element).namespaceURI === W && (name === undefined || (node as Element).localName === name);

function elementChildren(parent: Element): Element[] {
  const result: Element[] = [];
  for (let n = parent.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) result.push(n as Element);
  return result;
}

function childW(parent: Element, name: string): Element | undefined {
  return elementChildren(parent).find((c) => isW(c, name));
}

/** Set one run property, replacing any existing one and keeping schema order. */
function setRunProperty(rPr: Element, name: string, attributes: Record<string, string> = {}): void {
  removeRunProperty(rPr, name);
  const prefix = rPr.prefix ?? 'w';
  const element = rPr.ownerDocument!.createElementNS(W, `${prefix}:${name}`);
  for (const [key, value] of Object.entries(attributes)) element.setAttributeNS(W, `${prefix}:${key}`, value);
  const rank = RPR_ORDER.indexOf(name);
  const before = elementChildren(rPr).find((c) => {
    if (!isW(c)) return true;
    const other = RPR_ORDER.indexOf(c.localName!);
    return other === -1 ? c.localName === 'rPrChange' : other > rank;
  });
  rPr.insertBefore(element, before ?? null);
}

function removeRunProperty(rPr: Element, name: string): void {
  for (const c of elementChildren(rPr)) if (isW(c, name)) rPr.removeChild(c);
}

/** Apply a change's formatting to a set of run properties (of a run, or of a paragraph mark). */
function applyChangeStyle(rPr: Element, kind: ChangeKind, colors: { insertedColor: string; deletedColor: string }): void {
  const style = kind === 'inserted' ? { ...CHANGE_STYLE.inserted, color: colors.insertedColor } : kind === 'deleted' ? { ...CHANGE_STYLE.deleted, color: colors.deletedColor } : CHANGE_STYLE[kind];
  setRunProperty(rPr, 'color', { val: style.color });
  if (style.underline) setRunProperty(rPr, 'u', { val: style.underline });
  if (style.strike) {
    // Single and double strikethrough exclude each other.
    removeRunProperty(rPr, 'strike');
    removeRunProperty(rPr, 'dstrike');
    setRunProperty(rPr, style.strike === 'double' ? 'dstrike' : 'strike');
  }
}

function runProperties(run: Element): Element {
  const existing = childW(run, 'rPr');
  if (existing) return existing;
  const rPr = run.ownerDocument!.createElementNS(W, `${run.prefix ?? 'w'}:rPr`);
  run.insertBefore(rPr, run.firstChild);
  return rPr;
}

/** The run properties of a paragraph's mark (w:pPr/w:rPr), created if absent. */
function markProperties(paragraph: Element): Element {
  const prefix = paragraph.prefix ?? 'w';
  let pPr = childW(paragraph, 'pPr');
  if (!pPr) {
    pPr = paragraph.ownerDocument!.createElementNS(W, `${prefix}:pPr`);
    paragraph.insertBefore(pPr, paragraph.firstChild);
  }
  let rPr = childW(pPr, 'rPr');
  if (!rPr) {
    rPr = paragraph.ownerDocument!.createElementNS(W, `${prefix}:rPr`);
    const before = elementChildren(pPr).find((c) => isW(c) && PPR_AFTER_RPR.has(c.localName!));
    pPr.insertBefore(rPr, before ?? null);
  }
  return rPr;
}

function rename(element: Element, localName: string): Element {
  const doc = element.ownerDocument!;
  const replacement = doc.createElementNS(W, `${element.prefix ?? 'w'}:${localName}`);
  for (let i = 0; i < element.attributes.length; i++) {
    const a = element.attributes.item(i)!;
    if (a.namespaceURI) replacement.setAttributeNS(a.namespaceURI, a.name, a.value);
    else replacement.setAttribute(a.name, a.value);
  }
  while (element.firstChild) replacement.appendChild(element.firstChild);
  element.parentNode!.replaceChild(replacement, element);
  return replacement;
}

/** One piece of the document in reading order, for counting changes. */
type Token = ChangeKind | 'unchanged' | 'boundary';

/** A piece with what the settling of paragraph marks needs to know of it (see PartConverter.settleMarks). */
interface Piece {
  kind: Token;
  /** The paragraph whose mark this piece is. */
  mark?: Element;
  /** The run this piece is. */
  run?: Element;
  /** The run itself holds text that is not blank. */
  words: boolean;
  /** For a run that holds text and nothing else: that text. */
  plain?: string;
  /** True when a paragraph mark sits inside a text box wrapped wholly in a change element. */
  inWholeChangedBox?: boolean;
}

/** Choices about how the static redline is laid out (see the decisions log in PLAN.md). */
export interface StaticRedlineStyleOptions {
  /** Where a phrase is replaced, show the deleted text before the inserted text. */
  deletionBeforeInsertion: boolean;
  /**
   * Take automatic numbering off paragraphs that were deleted or moved away, so
   * that the remaining clause numbers are exactly those of the modified document.
   */
  unnumberRemovedParagraphs: boolean;
  /** Type the old clause number, struck through, in front of a removed numbered paragraph. */
  showOldNumbers: boolean;
  /** Shade unchanged text whose bold, italic, underline, capitals or hidden-text setting changed. */
  markFormattingChanges: boolean;
  /** The colour of inserted text: the standard blue, or the alternative where a document itself uses blue double underline. */
  insertedColor: string;
  /** The colour of deleted text (see DELETED_COLOR). */
  deletedColor: string;
}

/**
 * Inserted text is blue unless one of the two documents itself contains text (or a paragraph mark) formatted
 * blue with a double underline, which a reader could not tell from an insertion. Then insertions are shown in
 * a dark magenta, and the legend says so (owner's decision, 2026-11-24).
 */
export const INSERTED_COLOR = { standard: '0000FF', alternative: 'AA00AA' } as const;
/**
 * Deleted text, on the same rule: red, unless one of the two documents itself contains text (or a paragraph mark)
 * formatted red with a strikethrough (found on a real contract). Then deletions are shown in a dark orange, and the
 * legend says so.
 */
export const DELETED_COLOR = { standard: 'FF0000', alternative: 'C55A11' } as const;

function usesLookInPart(
  xml: string,
  styles: StyleSheet | undefined,
  skipDeleted: boolean,
  directMatches: (rPr: Element | undefined) => boolean,
  effectiveMatches: (look: { color?: string; strike: boolean; doubleUnderline: boolean; hidden: boolean }) => boolean,
): boolean {
  const root = new DOMParser().parseFromString(xml, 'application/xml').documentElement as unknown as Element;
  const walk = (element: Element, paragraph: Element | undefined): boolean => {
    for (const c of elementChildren(element)) {
      if (isW(c)) {
        const name = c.localName!;
        if (PROPERTY_CHANGE_RECORDS.has(name)) continue;
        if (skipDeleted && (name === 'del' || name === 'moveFrom') && !(isW(element) && FLAG_PARENTS.has(element.localName!))) continue;
        if (name === 'pPr') {
          const mark = childW(c, 'rPr');
          if (mark && !(skipDeleted && hasFlag(mark, ['del', 'moveFrom'])) && directMatches(mark)) return true;
          continue;
        }
        if (name === 'p') {
          if (walk(c, c)) return true;
          continue;
        }
        if (name === 'r') {
          const rPr = childW(c, 'rPr');
          const content = elementChildren(c).filter((x) => !isW(x, 'rPr'));
          if (content.length > 0) {
            if (directMatches(rPr)) return true;
            if (styles) {
              const hasVisible = content.some((x) => !isW(x, 'lastRenderedPageBreak') && (!isW(x, 't') && !isW(x, 'delText') ? true : shownText(x) !== ''));
              if (hasVisible) {
                const look = styles.effectiveLook(rPr, paragraph);
                if (!look.hidden && effectiveMatches(look)) return true;
              }
            }
          }
          for (const inner of content) if (walk(inner, paragraph)) return true;
          continue;
        }
      }
      if (walk(c, paragraph)) return true;
    }
    return false;
  };
  return walk(root, undefined);
}

/** Whether a part's own visible runs or paragraph marks carry red with a (single) strikethrough. */
export function usesDeletionLook(xml: string, styles?: StyleSheet, skipDeleted = false): boolean {
  if ((!/FF0000/i.test(xml) && !styles?.hasColorHex(DELETED_COLOR.standard)) || (!/<(?:[\w.-]+:)?strike\b/.test(xml) && !styles?.hasStrike)) return false;
  return usesLookInPart(
    xml,
    styles,
    skipDeleted,
    (rPr) => {
      if (!rPr) return false;
      const color = elementChildren(rPr).find((c) => isW(c, 'color'));
      const strike = elementChildren(rPr).find((c) => isW(c, 'strike'));
      const struck = !!strike && !['0', 'false', 'off'].includes(strike.getAttributeNS(W, 'val') ?? '');
      return !!color && !color.getAttributeNS(W, 'themeColor') && color.getAttributeNS(W, 'val')?.toUpperCase() === DELETED_COLOR.standard && struck;
    },
    (look) => look.color === DELETED_COLOR.standard && look.strike,
  );
}

/** Whether a part's own visible runs or paragraph marks carry blue with a double underline. */
export function usesInsertionLook(xml: string, styles?: StyleSheet, skipDeleted = false): boolean {
  if ((!/0000FF/i.test(xml) && !styles?.hasColorHex(INSERTED_COLOR.standard)) || (!(/<(?:[\w.-]+:)?u\b/.test(xml) && /["']double["']/.test(xml)) && !styles?.hasDoubleUnderline)) return false;
  return usesLookInPart(
    xml,
    styles,
    skipDeleted,
    (rPr) => {
      if (!rPr) return false;
      const color = elementChildren(rPr).find((c) => isW(c, 'color'));
      const underline = elementChildren(rPr).find((c) => isW(c, 'u'));
      return !!color && !color.getAttributeNS(W, 'themeColor') && color.getAttributeNS(W, 'val')?.toUpperCase() === INSERTED_COLOR.standard && underline?.getAttributeNS(W, 'val') === 'double';
    },
    (look) => look.color === INSERTED_COLOR.standard && look.doubleUnderline,
  );
}

export const DEFAULT_STYLE_OPTIONS: StaticRedlineStyleOptions = { deletionBeforeInsertion: true, unnumberRemovedParagraphs: true, showOldNumbers: true, markFormattingChanges: true, insertedColor: INSERTED_COLOR.standard, deletedColor: DELETED_COLOR.standard };

const hasFlag = (properties: Element | undefined, names: string[]): boolean => !!properties && kids(properties).some((c) => isWord(c) && names.includes(c.localName!));

/** Is this element inside a tracked wrapper of one of these kinds? */
function insideWrapper(node: Element, names: string[]): boolean {
  for (let n: Node | null = node.parentNode; n; n = n.parentNode) {
    if (!isWord(n) || !names.includes(n.localName!)) continue;
    const parent = n.parentNode as Element | null;
    if (!(parent && isWord(parent) && FLAG_PARENTS.has(parent.localName!))) return true;
  }
  return false;
}

function nearestParagraph(node: Element): Element | undefined {
  for (let n: Node | null = node.parentNode; n; n = n.parentNode) if (isWord(n, 'p')) return n;
  return undefined;
}

/**
 * Shade a run, or just the characters of it whose formatting changed
 * (splitting the run where needed). `changed` has one entry per character of
 * the run's text, in order.
 */
function shadeRun(run: Element, changed: boolean[]): void {
  const shade = (target: Element): void => setRunProperty(runProperties(target), 'shd', { val: 'clear', color: 'auto', fill: FORMAT_CHANGE_FILL });
  if (changed.every((c) => c)) {
    shade(run);
    return;
  }
  // Mixed: rebuild the run as a sequence of runs, each wholly changed or wholly unchanged.
  const parent = run.parentNode!;
  const doc = run.ownerDocument!;
  const rPr = kid(run, 'rPr');
  let at = 0;
  let current: { element: Element; changed: boolean } | undefined;
  const piece = (isChanged: boolean): Element => {
    if (!current || current.changed !== isChanged) {
      const element = doc.createElementNS(W, run.nodeName);
      if (rPr) element.appendChild(rPr.cloneNode(true));
      parent.insertBefore(element, run);
      if (isChanged) shade(element);
      current = { element, changed: isChanged };
    }
    return current.element;
  };
  for (const child of kids(run)) {
    if (child === rPr) continue;
    if (!isWord(child, 't') && !isWord(child, 'delText')) {
      // Tabs, breaks and the like stay with the text before them (or after, at the start of the run).
      piece(current?.changed ?? changed[at] ?? false).appendChild(child);
      continue;
    }
    const text = shownText(child);
    let start = 0;
    while (start < text.length) {
      const flag = changed[at + start]!;
      let end = start;
      while (end < text.length && changed[at + end] === flag) end++;
      const part = doc.createElementNS(W, child.nodeName);
      part.setAttribute('xml:space', 'preserve');
      part.appendChild(doc.createTextNode(text.slice(start, end)));
      piece(flag).appendChild(part);
      start = end;
    }
    at += text.length;
  }
  parent.removeChild(run);
}

/**
 * Before conversion, while the tracked changes still say what is kept and what
 * is deleted: shade unchanged text whose formatting differs from the original's,
 * or which links somewhere else than it did (or has gained or lost a link).
 */
function markFormattingChanges(root: Element, original: OriginalContext): void {
  const resolve: LinkResolver = original.linkTarget ?? (() => undefined);
  for (const unit of unitsOf(root)) {
    // This unit as the original had it: unchanged and deleted text, in order.
    const pieces: { run: Element; kept: boolean; bits: number; link: string; length: number }[] = [];
    let text = '';
    const runs = unit.getElementsByTagNameNS(W, 'r');
    for (let i = 0; i < runs.length; i++) {
      const run = runs.item(i) as Element;
      if (insideWrapper(run, ['ins', 'moveTo'])) continue;
      // A layout note is the redline's own: it is no part of the text that is lined up with the original (review finding).
      if (kid(kid(nearestParagraph(run), 'pPr'), 'pStyle')?.getAttributeNS(W, 'val') === LAYOUT_NOTE_STYLE) continue;
      const kept = !insideWrapper(run, ['del', 'moveFrom']);
      let length = 0;
      for (const child of kids(run)) {
        if (isWord(child, 't') || isWord(child, 'delText')) {
          const shown = shownText(child);
          text += shown;
          length += shown.length;
        }
      }
      if (length > 0) pieces.push({ run, kept, bits: original.styles.bits(kid(run, 'rPr'), nearestParagraph(run)), link: linkKey(run, resolve), length });
    }
    // Find the same unit in the original by its text; when multiple stories share identical text
    // (e.g. two footers in different sections), prefer the one whose formatting matches best.
    const unused = original.info.streams.filter((s) => !s.used && s.kind === root.localName && s.stream.text === text);
    const candidates = unused.length > 0 ? unused : original.info.streams.filter((s) => s.kind === root.localName && s.stream.text === text);
    if (candidates.length === 0) continue;
    let match = candidates[0]!;
    if (candidates.length > 1) {
      let bestMismatch = Infinity;
      for (const cand of candidates) {
        let mismatch = 0;
        let pos = 0;
        for (const p of pieces) {
          for (let k = 0; k < p.length; k++) {
            if (cand.stream.bits[pos + k] !== p.bits) mismatch++;
          }
          pos += p.length;
        }
        if (mismatch < bestMismatch) {
          bestMismatch = mismatch;
          match = cand;
        }
      }
    }
    match.used = true;
    let at = 0;
    for (const piece of pieces) {
      const changed: boolean[] = [];
      for (let k = 0; k < piece.length; k++) changed.push(piece.kept && (match.stream.bits[at + k] !== piece.bits || match.stream.links[at + k] !== piece.link));
      // Deleted text is shown as it looked in the original. If its surroundings
      // changed (its paragraph's style, say) so that it would now look different,
      // state the original look on the run itself.
      if (!piece.kept) {
        const was = match.stream.bits[at]!;
        const uniform = match.stream.bits.slice(at, at + piece.length).every((b) => b === was);
        if (uniform && was !== piece.bits) {
          for (const [name, bit] of Object.entries(BIT)) {
            if (name === 'strike' || name === 'dstrike' || (was & bit) === (piece.bits & bit)) continue; // strikethrough is set by the deletion itself
            const on = (was & bit) !== 0;
            setRunProperty(runProperties(piece.run), name, name === 'u' ? { val: on ? 'single' : 'none' } : on ? {} : { val: '0' });
          }
        }
      }
      at += piece.length;
      if (changed.some((c) => c)) shadeRun(piece.run, changed);
    }
  }
}

/**
 * Before conversion: text that stays, in a paragraph whose mark is removed. In the modified document that text is
 * part of the paragraph it joins, and is formatted by that paragraph's style (found on a real contract: a word
 * that became the start of a bold heading). The static redline shows it in the paragraph it sits in, so where the
 * two styles would make it look different, the look it has in the modified document is stated on the text itself.
 */
function stateLookOfJoinedText(root: Element, styles: StyleSheet): void {
  const markRemoved = (paragraph: Element): boolean => hasFlag(kid(kid(paragraph, 'pPr'), 'rPr'), ['del', 'moveFrom']);
  const paragraphs = root.getElementsByTagNameNS(W, 'p');
  for (let i = 0; i < paragraphs.length; i++) {
    const paragraph = paragraphs.item(i) as Element;
    if (!markRemoved(paragraph)) continue;
    // The paragraph it joins: the next one whose mark stays. Only paragraphs directly after one another join.
    let joined: Element | undefined = paragraph;
    while (joined && markRemoved(joined)) {
      let next: Node | null = joined.nextSibling;
      // Markers that hold no content (bookmarks and the like) do not keep paragraphs apart.
      while (next && (next.nodeType !== 1 || (isWord(next) && /^(bookmarkStart|bookmarkEnd|proofErr|permStart|permEnd|commentRangeStart|commentRangeEnd|move(From|To)Range(Start|End))$/.test((next as Element).localName!)))) next = next.nextSibling;
      joined = next && isWord(next, 'p') ? (next as Element) : undefined;
    }
    if (!joined) continue;
    const runs = paragraph.getElementsByTagNameNS(W, 'r');
    for (let j = 0; j < runs.length; j++) {
      const run = runs.item(j) as Element;
      if (nearestParagraph(run) !== paragraph || insideWrapper(run, ['del', 'moveFrom'])) continue;
      const rPr = kid(run, 'rPr');
      const here = styles.bits(rPr, paragraph);
      const there = styles.bits(rPr, joined);
      if (here === there) continue;
      for (const [name, bit] of Object.entries(BIT)) {
        if ((here & bit) === (there & bit)) continue;
        const on = (there & bit) !== 0;
        setRunProperty(runProperties(run), name, name === 'u' ? { val: on ? 'single' : 'none' } : on ? {} : { val: '0' });
      }
    }
  }
}

/** The original's clause number for each paragraph of the main document that the original had. */
function oldNumbers(root: Element, original: OriginalContext): Map<Element, string> {
  const result = new Map<Element, string>();
  const paragraphs = paragraphsInCountingOrder(
    root,
    (paragraph) => !hasFlag(kid(kid(paragraph, 'pPr'), 'rPr'), ['ins', 'moveTo']),
    (element) => {
      if (!isWord(element)) return true;
      const parent = element.parentNode as Element;
      if ((element.localName === 'ins' || element.localName === 'moveTo') && !(isWord(parent) && FLAG_PARENTS.has(parent.localName!))) return false;
      if (element.localName === 'tr' && hasFlag(kid(element, 'trPr'), ['ins'])) return false;
      if (element.localName === 'tc' && hasFlag(kid(element, 'tcPr'), ['cellIns'])) return false;
      return true;
    },
  );
  // Only if the paragraphs line up one for one with the original's can the numbers be trusted.
  if (paragraphs.length !== original.info.bodyNumbers.length) return result;
  // Old numbers are shown in the main text itself, not inside its text boxes (PLAN.md; found on real contracts: a
  // text box holding a numbered note, removed whole and put back by the engine, was given one and withheld).
  const inTextBox = (paragraph: Element): boolean => {
    for (let up = paragraph.parentNode; up; up = up.parentNode) if (isWord(up, 'txbxContent')) return true;
    return false;
  };
  paragraphs.forEach((paragraph, index) => {
    if (!inTextBox(paragraph)) result.set(paragraph, original.info.bodyNumbers[index]!);
  });
  return result;
}

/** Count formatting changes: unbroken stretches of shaded runs within one paragraph. */
function countShadedStretches(root: Element): number {
  let count = 0;
  const paragraphs = root.getElementsByTagNameNS(W, 'p');
  for (let i = 0; i < paragraphs.length; i++) {
    let shadedBefore = false;
    const visit = (parent: Element): void => {
      for (const child of kids(parent)) {
        if (child.namespaceURI === W && child.localName === 'r') {
          const rPr = kid(child, 'rPr');
          if (!kids(child).some((c) => c !== rPr)) continue;
          const shaded = kid(rPr, 'shd')?.getAttributeNS(W, 'fill')?.toUpperCase() === FORMAT_CHANGE_FILL;
          // (A paragraph break note is a change by itself, whatever shaded text stands before it.)
          const note = kid(rPr, 'rStyle')?.getAttributeNS(W, 'val') === PARAGRAPH_SIGN_STYLE;
          if (note || (shaded && !shadedBefore)) count++;
          shadedBefore = shaded && !note;
        } else if (child.namespaceURI === W && ['hyperlink', 'sdt', 'sdtContent', 'smartTag', 'fldSimple', 'customXml'].includes((child as Element).localName ?? '')) visit(child as Element);
      }
    };
    visit(paragraphs.item(i) as Element);
  }
  return count;
}

/** Paragraph properties that come before w:numPr in Word's schema order. */
const PPR_BEFORE_NUMPR = new Set(['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl']);

class PartConverter {
  /** Every run with content, every paragraph mark and every boundary, in reading order. */
  private readonly pieces: Piece[] = [];
  /** Rows and cells that were themselves inserted or deleted. */
  private readonly cellChange = new Map<Element, ChangeKind>();

  constructor(
    private readonly options: StaticRedlineStyleOptions,
    private readonly oldNumberOf: Map<Element, string> = new Map(),
  ) {}

  /** Type the old clause number, struck through like the paragraph it belongs to, at the start of a removed paragraph. */
  private addOldNumber(paragraph: Element, label: string, kind: ChangeKind): void {
    const doc = paragraph.ownerDocument!;
    const prefix = paragraph.prefix ?? 'w';
    const make = (name: string): Element => doc.createElementNS(W, `${prefix}:${name}`);
    const run = make('r');
    const rPr = make('rPr');
    const style = make('rStyle');
    style.setAttributeNS(W, `${prefix}:val`, OLD_NUMBER_STYLE);
    rPr.appendChild(style);
    run.appendChild(rPr);
    applyChangeStyle(rPr, kind, this.options);
    const text = make('t');
    text.setAttribute('xml:space', 'preserve');
    text.appendChild(doc.createTextNode(label));
    run.appendChild(text);
    run.appendChild(make('tab'));
    const first = kids(paragraph).find((c) => !isWord(c, 'pPr'));
    paragraph.insertBefore(run, first ?? null);
  }

  /** Print the note at the very end of a paragraph: its own character style, the shading of a formatting change, and what it says. */
  /**
   * A line of a fixed height too small for the note would cut it off, and so would a table row of any fixed height:
   * a spacer row of 2 points in a signature table, or a row of one line whose narrow first cell wraps the note onto
   * a second. Where the paragraph states such a line height, or a row around it (at any depth) a fixed height, that
   * height becomes a least height, so the line or row grows to show the note.
   */
  private makeRoomForNote(paragraph: Element): void {
    const spacing = kid(kid(paragraph, 'pPr'), 'spacing');
    if (spacing?.getAttributeNS(W, 'lineRule') === 'exact' && !(Number(spacing.getAttributeNS(W, 'line')) >= NOTE_ROOM)) {
      spacing.setAttributeNS(W, `${spacing.prefix ?? 'w'}:lineRule`, 'atLeast');
    }
    for (let up: Node | null = paragraph.parentNode; up && up.nodeType === 1; up = up.parentNode) {
      if (!isWord(up, 'tr')) continue;
      const height = kid(kid(up as Element, 'trPr'), 'trHeight');
      if (height?.getAttributeNS(W, 'hRule') === 'exact') height.setAttributeNS(W, `${height.prefix ?? 'w'}:hRule`, 'atLeast');
    }
  }

  private addBreakNote(paragraph: Element, says: string): void {
    const doc = paragraph.ownerDocument!;
    const prefix = paragraph.prefix ?? 'w';
    const make = (name: string, attributes: Record<string, string> = {}): Element => {
      const element = doc.createElementNS(W, `${prefix}:${name}`);
      for (const [key, value] of Object.entries(attributes)) element.setAttributeNS(W, `${prefix}:${key}`, value);
      return element;
    };
    this.makeRoomForNote(paragraph);
    const run = make('r');
    const rPr = run.appendChild(make('rPr'));
    rPr.appendChild(make('rStyle', { val: PARAGRAPH_SIGN_STYLE }));
    // (Word's file format lets no style speak of highlighting, so the note says for itself that it has none.)
    rPr.appendChild(make('highlight', { val: 'none' }));
    rPr.appendChild(make('shd', { val: 'clear', color: 'auto', fill: FORMAT_CHANGE_FILL }));
    const text = run.appendChild(make('t'));
    text.setAttribute('xml:space', 'preserve');
    text.appendChild(doc.createTextNode(says));
    paragraph.appendChild(run);
  }

  /**
   * After the whole part is converted: how each changed paragraph mark is shown.
   *
   * A paragraph mark is not printed, so a paragraph break that came or went shows only through something else.
   * What shows it is a whole paragraph that came or went with it (PLAN.md, Stage 9 revised):
   *
   *  - the mark's own paragraph is that change from end to end and holds words (a clause added or removed whole);
   *  - or its own paragraph is that change and holds no words, and stands between such paragraphs of words (an
   *    empty line inside an added block);
   *  - or the paragraph after it is that change from end to end, holds words, and keeps a mark of its own that
   *    did not change (a clause added at the end of a table cell);
   *  - or it stands in a table row that is that change from end to end and holds words (the row came or went).
   *
   * Such a mark is formatted as the change, as its clause number then is. Any other changed mark (a clause
   * divided in two, two joined, with or without a word changed beside the break; an empty line or a table row with
   * no words that came or went) is a change of layout: it gets a note in words, on the shading of a formatting
   * change, and is itself left unformatted, so that it counts as no insertion or deletion. A table row that is one
   * change from end to end, holds no words, and would get a note at the end of every cell says so once instead.
   *
   * A note is itself unchanged text at the end of its paragraph, so giving one mark a note can leave another
   * without what showed it: the marks are settled until nothing changes. The Checker judges the finished file by
   * the same rule, in its own code (unshownParagraphMarks).
   *
   * The space beside such a break. Dividing a clause usually removes the space that stood between the two
   * sentences, and joining two adds one. Ordinary spaces that came or went exactly at a noted break (a whole
   * stretch of nothing else, of the opposite kind, directly before the mark or at the start of the next
   * paragraph) are left out: the note stands for them, and the Checker does not compare spaces at that point.
   */
  settleMarks(): void {
    const pieces = this.pieces;
    interface Paragraph {
      piece: Piece;
      /** The pieces of the runs that are this paragraph's own (not those of a text box inside it). */
      runs: Piece[];
      /** The change the mark showed before it was given a note. */
      noted?: ChangeKind;
      /** The table rows the paragraph stands in, innermost first. */
      rows: Element[];
      /** Whether the paragraph holds an equation: content that is no run, so nothing here says whether it changed. */
      equation: boolean;
      /** What the paragraph stands directly in: the body, a table cell, a content control. */
      parent: Node | null;
    }
    const isChange = (kind: Token): kind is ChangeKind => kind !== 'unchanged' && kind !== 'boundary';
    const ancestor = (from: Element, names: string[]): Element | undefined => {
      for (let up = from.parentNode as Element | null; up && up.nodeType === 1; up = up.parentNode as Element | null) if (isWord(up) && names.includes(up.localName!)) return up;
      return undefined;
    };
    const rowsOf = (from: Element): Element[] => {
      const rows: Element[] = [];
      for (let row = ancestor(from, ['tr']); row; row = ancestor(row, ['tr'])) rows.push(row);
      return rows;
    };

    // The paragraphs of each text (the part itself, each footnote, each text box), in reading order.
    const paragraphOf = new Map<Element, Paragraph>();
    const texts = new Map<Element | null, Paragraph[]>();
    for (const piece of pieces) {
      if (!piece.mark) continue;
      const equations = piece.mark.getElementsByTagNameNS(MATH, 'oMath');
      let equation = false;
      for (let i = 0; i < equations.length && !equation; i++) equation = ancestor(equations.item(i) as Element, ['p']) === piece.mark;
      const paragraph: Paragraph = { piece, runs: [], rows: rowsOf(piece.mark), equation, parent: piece.mark.parentNode };
      paragraphOf.set(piece.mark, paragraph);
      const text = ancestor(piece.mark, ['txbxContent', 'footnote', 'endnote', 'comment']) ?? null;
      if (!texts.has(text)) texts.set(text, []);
      texts.get(text)!.push(paragraph);
    }
    for (const piece of pieces) {
      const home = piece.run && ancestor(piece.run, ['p']);
      if (home) paragraphOf.get(home)?.runs.push(piece);
    }
    // What each table row holds: the kinds of everything in it, and whether any of it is words.
    const rowHolds = new Map<Element, { kinds: Set<Token>; words: boolean }>();
    for (const piece of pieces) {
      const element = piece.mark ?? piece.run;
      if (!element) continue;
      for (const row of rowsOf(element)) {
        if (!rowHolds.has(row)) rowHolds.set(row, { kinds: new Set(), words: false });
        const holds = rowHolds.get(row)!;
        holds.kinds.add(piece.kind);
        if (piece.words) holds.words = true;
      }
    }
    // (A row that holds an equation is not known to be one change from end to end.)
    for (const paragraph of paragraphOf.values()) if (paragraph.equation) for (const row of paragraph.rows) rowHolds.get(row)?.kinds.add('unchanged');
    // What went with a paragraph that went: text deleted and text moved away (a clause moved with a word of it
    // dropped on the way is gone from end to end all the same). Likewise what came: inserted, and moved here.
    const withKind = (kind: ChangeKind): Token[] => (kind === 'inserted' || kind === 'movedTo' ? ['inserted', 'movedTo'] : ['deleted', 'movedFrom']);
    const isAll = (row: Element, kind: ChangeKind): boolean => {
      const holds = rowHolds.get(row);
      return !!holds && holds.kinds.size > 0 && [...holds.kinds].every((held) => withKind(kind).includes(held));
    };

    // A paragraph that is one change from end to end: every run of it, no note at its end, and nothing in it that
    // is no run (an equation). `whole` takes a move and what was dropped or added on the way as one change (a clause
    // of words is seen to have gone or come all the same); `exact` asks for the one kind and nothing else.
    const allOf = (paragraph: Paragraph | undefined, kinds: Token[]): paragraph is Paragraph =>
      !!paragraph && !paragraph.noted && !paragraph.equation && paragraph.runs.every((run) => kinds.includes(run.kind));
    const whole = (paragraph: Paragraph | undefined, kind: ChangeKind): paragraph is Paragraph => allOf(paragraph, withKind(kind));
    const exact = (paragraph: Paragraph | undefined, kind: ChangeKind): paragraph is Paragraph => allOf(paragraph, [kind]);
    // Two paragraphs that follow one another directly: neighbours in the text, and in the same cell, body or control
    // (never the last line of one table cell and the first of the next, or a line and the table after it).
    const beside = (one: Paragraph | undefined, other: Paragraph | undefined): boolean => !!one && !!other && one.parent === other.parent;
    const wordy = (paragraph: Paragraph): boolean => paragraph.runs.some((run) => run.words);
    const shown = (list: Paragraph[], at: number, kind: ChangeKind): boolean => {
      const own = list[at]!;
      if (own.rows.some((row) => isAll(row, kind) && rowHolds.get(row)!.words)) return true;
      if (whole(own, kind) && wordy(own)) return true;
      if (exact(own, kind)) {
        // An empty line inside a block: paragraphs of words of this very change directly before and after it,
        // nothing but such empty lines between. (Not a block that moved: an empty line set into a moved block is new,
        // and the green clauses around it would not show that.)
        const blank = (paragraph: Paragraph | undefined): boolean => exact(paragraph, kind) && !wordy(paragraph) && paragraph.piece.kind === kind;
        let before = at;
        while (beside(list[before - 1], list[before]) && blank(list[before - 1])) before--;
        let after = at;
        while (beside(list[after], list[after + 1]) && blank(list[after + 1])) after++;
        const first = beside(list[before - 1], list[before]) ? list[before - 1] : undefined;
        const last = beside(list[after], list[after + 1]) ? list[after + 1] : undefined;
        if (exact(first, kind) && wordy(first) && first.piece.kind === kind && exact(last, kind) && wordy(last)) return true;
      }
      // The paragraph directly after it came or went whole, and keeps a mark of its own that this change did not touch.
      const next = beside(own, list[at + 1]) ? list[at + 1] : undefined;
      return exact(next, kind) && wordy(next) && next.piece.kind !== kind;
    };
    const isInHiddenNote = (el: Element): boolean => {
      const note = ancestor(el, ['footnote', 'endnote']);
      if (!note) return false;
      const type = note.getAttributeNS(W, 'type') || note.getAttribute('w:type') || '';
      return type === 'separator' || type === 'continuationSeparator' || type === 'continuationNotice';
    };
    for (let settled = false; !settled; ) {
      settled = true;
      for (const list of texts.values()) {
        const unshown = list.filter((paragraph, at) => isChange(paragraph.piece.kind) && !shown(list, at, paragraph.piece.kind));
        for (const paragraph of unshown) {
          if ((paragraph.piece.mark && isInHiddenNote(paragraph.piece.mark)) || (paragraph.piece.inWholeChangedBox && !wordy(paragraph))) {
            // An unshown mark in a hidden separator/continuation note or empty line in a wholly deleted/inserted text box: do not emit a label.
            paragraph.piece.kind = 'unchanged';
            settled = false;
            continue;
          }
          paragraph.noted = paragraph.piece.kind as ChangeKind;
          paragraph.piece.kind = 'unchanged';
          // (The row the mark stands in is no longer one change from end to end.)
          for (const row of paragraph.rows) rowHolds.get(row)!.kinds.add('unchanged');
          settled = false;
        }
      }
    }

    // A table row that came or went whole, holds no words, and has a note due at the end of every cell: the row
    // says so once, at the end of its first cell. (A cell exists for as long as its last paragraph mark does.)
    const rowNote = new Map<Paragraph, string | undefined>();
    const rowsSeen = new Set<Element>();
    for (const paragraph of paragraphOf.values()) {
      const row = paragraph.rows[0];
      const kind = paragraph.noted;
      if (!row || !kind || rowsSeen.has(row)) continue;
      rowsSeen.add(row);
      const says = ROW_NOTE[kind];
      const ends = this.cellEndsOf(row)?.map((end) => paragraphOf.get(end));
      if (!says || !ends || !ends.every((end): end is Paragraph => !!end && end.noted === kind)) continue;
      // Everything in the row is that change (so the row came or went whole), and none of it is words.
      const inRow = [...paragraphOf.values()].filter((other) => other.rows.includes(row));
      if (!inRow.every((other) => (other.noted ?? other.piece.kind) === kind && other.runs.every((run) => run.kind === kind && !run.words))) continue;
      ends.forEach((end, index) => rowNote.set(end, index === 0 ? says : undefined));
    }

    const gone = new Set<Piece>();
    const nextParagraph = (paragraph: Element): Element | undefined => {
      let next: Node | null = paragraph.nextSibling;
      while (next && (next.nodeType !== 1 || (isW(next) && BETWEEN_PARAGRAPHS.test((next as Element).localName!)))) next = next.nextSibling;
      return isW(next, 'p') ? next : undefined;
    };
    pieces.forEach((piece, at) => {
      const settledAs = piece.mark && paragraphOf.get(piece.mark);
      if (!settledAs) return;
      const kind = settledAs.noted;
      // A mark that the words show: formatted as the change.
      if (!kind) {
        if (isChange(piece.kind)) applyChangeStyle(markProperties(piece.mark!), piece.kind, this.options);
        return;
      }
      const paragraph = piece.mark!;
      if (rowNote.has(settledAs)) {
        const says = rowNote.get(settledAs);
        if (says) this.addBreakNote(paragraph, says);
        return;
      }
      const opposite: Token | undefined = kind === 'inserted' ? 'deleted' : kind === 'deleted' ? 'inserted' : undefined;
      if (opposite) {
        // A whole stretch of the opposite kind, on one side of the mark, that is spaces of `home` and nothing else.
        const spacesOnly = (from: number, step: 1 | -1, home: Element | undefined): Piece[] => {
          const found: Piece[] = [];
          let k = from;
          for (; pieces[k] && pieces[k]!.kind === opposite; k += step) {
            const one = pieces[k]!;
            if (one.mark || !/^ +$/.test(one.plain ?? '') || !home || one.run!.parentNode !== home) return [];
            found.push(one);
          }
          return found;
        };
        // The spaces at the start of the next paragraph stay where, in the document that lacks this break, they are
        // all that the next line holds of its text: left out, the paragraph would end on a line that shows none of
        // it. (Found by the second review, on a table cell whose line lost its last space and gained a line below.)
        const following = nextParagraph(paragraph);
        let after = spacesOnly(at + 1, 1, following);
        const absentWithBreak: Token[] = kind === 'inserted' ? ['inserted', 'movedTo'] : ['deleted', 'movedFrom'];
        // (Text that is printed: a run that holds a comment mark and nothing else shows nothing on the line.)
        const stays = (run: Piece): boolean => !after.includes(run) && !gone.has(run) && !absentWithBreak.includes(run.kind) && runPrints(run.run!);
        if (!following || !paragraphOf.get(following)?.runs.some(stays)) after = [];
        for (const one of [...spacesOnly(at - 1, -1, paragraph), ...after]) {
          if (gone.has(one)) continue;
          gone.add(one);
          one.run!.parentNode!.removeChild(one.run!);
        }
      }
      // (A paragraph break does not move by itself: one that the engine calls moved came here, or went from there.)
      this.addBreakNote(paragraph, BREAK_NOTE[kind === 'movedFrom' ? 'deleted' : kind === 'movedTo' ? 'inserted' : kind]);
    });
    // A changed run that holds an empty piece of text and nothing else (the engine writes one in a paragraph it
    // adds empty) prints nothing. Where nothing printed is marked with it, it goes: it would be counted as a change.
    for (let i = 0; i < pieces.length; ) {
      const kind = pieces[i]!.kind;
      let j = i + 1;
      while (j < pieces.length && pieces[j]!.kind === kind) j++;
      if (isChange(kind) && pieces.slice(i, j).every((piece) => piece.run && piece.plain === '')) {
        for (const piece of pieces.slice(i, j)) {
          if (gone.has(piece)) continue;
          gone.add(piece);
          piece.run!.parentNode!.removeChild(piece.run!);
        }
      }
      i = j;
    }
    if (gone.size > 0) {
      let write = 0;
      for (let i = 0; i < pieces.length; i++) {
        const piece = pieces[i]!;
        if (!gone.has(piece)) pieces[write++] = piece;
      }
      pieces.length = write;
    }
  }

  /** The paragraph that ends a table cell: the last thing in it, looking into a content control that wraps it. */
  private cellEndOf(cell: Element): Element | undefined {
    const blocks = kids(cell).filter((c: Element): boolean => isWord(c, 'p') || isWord(c, 'tbl') || isWord(c, 'sdt'));
    const last = blocks[blocks.length - 1];
    if (!last || !isWord(last)) return undefined;
    if ((last as Element).localName === 'p') return last;
    if ((last as Element).localName !== 'sdt') return undefined;
    const content = kids(last).find((c: Element): boolean => isWord(c, 'sdtContent'));
    return content ? this.cellEndOf(content) : undefined;
  }

  /**
   * The paragraph that ends each cell of a row, in reading order. Undefined where the row is not built in the plain
   * way (a cell in some other wrapper, a cell that does not end in a paragraph): such a row keeps a note for each mark.
   */
  private cellEndsOf(row: Element): Element[] | undefined {
    const ends: Element[] = [];
    for (const child of kids(row)) {
      const name: string = isWord(child) ? (child as Element).localName! : '';
      let cells: Element[];
      if (name === 'tc') cells = [child];
      else if (name === 'sdt') {
        cells = kids(child).filter((c: Element): boolean => isWord(c, 'sdtContent')).flatMap((c) => kids(c));
        if (cells.some((c: Element): boolean => !isWord(c, 'tc'))) return undefined;
      } else if (name === 'trPr' || name === 'tblPrEx' || BETWEEN_PARAGRAPHS.test(name)) continue;
      else return undefined;
      for (const cell of cells) {
        const end = this.cellEndOf(cell);
        if (!end) return undefined;
        ends.push(end);
      }
    }
    return ends.length > 0 ? ends : undefined;
  }

  /** The pieces' kinds in reading order, for counting (after settleMarks). */
  get tokens(): Token[] {
    return this.pieces.map((piece) => piece.kind);
  }

  /** Within each unbroken group of insertions and deletions, put the deletions first. */
  private putDeletionsFirst(parent: Element): void {
    const children = elementChildren(parent);
    let i = 0;
    while (i < children.length) {
      let j = i;
      while (j < children.length && (isW(children[j], 'ins') || isW(children[j], 'del')) && children[j]!.previousSibling === (j > i ? children[j - 1] : children[j]!.previousSibling)) j++;
      if (j - i > 1) {
        const group = children.slice(i, j);
        const after = group[group.length - 1]!.nextSibling;
        for (const node of [...group.filter((n) => isW(n, 'del')), ...group.filter((n) => isW(n, 'ins'))]) parent.insertBefore(node, after);
      }
      i = Math.max(j, i + 1);
    }
  }

  /** The change a paragraph's own mark states (a mark inside a paragraph that moved whole reads as moved). */
  private statedMarkKind(paragraph: Element, inherited?: ChangeKind): ChangeKind | undefined {
    const pPr = childW(paragraph, 'pPr');
    const markRPr = pPr && childW(pPr, 'rPr');
    let markKind = inherited;
    if (markRPr) {
      for (const flag of elementChildren(markRPr)) {
        if (isW(flag) && flag.localName! in WRAPPER_KIND) markKind = WRAPPER_KIND[flag.localName!];
      }
    }
    // The engine marks the paragraph mark of a moved paragraph as plainly
    // inserted or deleted. If everything in the paragraph is one move, the mark
    // belongs to that move, so the whole paragraph reads as moved.
    const content = this.inlineContent(paragraph);
    if (content.length > 0 && (markKind === 'deleted' || markKind === 'inserted')) {
      const move = markKind === 'deleted' ? 'moveFrom' : 'moveTo';
      if (content.every((c) => isW(c, move))) markKind = WRAPPER_KIND[move];
    }
    return markKind;
  }

  private inlineContent(paragraph: Element): Element[] {
    return elementChildren(paragraph).filter((c) => isW(c) && (c.localName === 'r' || c.localName! in WRAPPER_KIND || c.localName === 'hyperlink' || c.localName === 'sdt' || c.localName === 'smartTag'));
  }

  private removeNumbering(paragraph: Element): void {
    const prefix = paragraph.prefix ?? 'w';
    const doc = paragraph.ownerDocument!;
    let pPr = childW(paragraph, 'pPr');
    if (!pPr) {
      pPr = doc.createElementNS(W, `${prefix}:pPr`);
      paragraph.insertBefore(pPr, paragraph.firstChild);
    }
    const existing = childW(pPr, 'numPr');
    if (existing) pPr.removeChild(existing);
    const numPr = doc.createElementNS(W, `${prefix}:numPr`);
    const numId = doc.createElementNS(W, `${prefix}:numId`);
    numId.setAttributeNS(W, `${prefix}:val`, '0'); // 0 means "no numbering", overriding any the style would give
    numPr.appendChild(numId);
    const before = elementChildren(pPr).find((c) => !(isW(c) && PPR_BEFORE_NUMPR.has(c.localName!)));
    pPr.insertBefore(numPr, before ?? null);
  }

  /** Convert everything under `node`. `kind` is the change the content is inside, if any. */
  convert(node: Element, kind: ChangeKind | undefined): void {
    for (const child of elementChildren(node)) this.visit(child, kind);
  }

  private visit(element: Element, kind: ChangeKind | undefined): void {
    if (!isW(element)) {
      this.convert(element, kind);
      return;
    }
    const name = element.localName!;
    const parent = element.parentNode as Element;

    if (PROPERTY_CHANGE_RECORDS.has(name) || RANGE_MARKERS.has(name) || CELL_FLAGS.has(name)) {
      parent.removeChild(element);
      return;
    }

    if (name in WRAPPER_KIND) {
      if (isW(parent) && FLAG_PARENTS.has(parent.localName!)) {
        parent.removeChild(element); // a flag; paragraph marks are styled in visitParagraph
        return;
      }
      // A wrapper round content: style what is inside, then dissolve the wrapper.
      const inner = WRAPPER_KIND[name]!;
      this.convert(element, inner);
      while (element.firstChild) parent.insertBefore(element.firstChild, element);
      parent.removeChild(element);
      return;
    }

    switch (name) {
      case 'tr':
      case 'tc': {
        // Note whether the row or cell itself was inserted or deleted, before its flags are removed.
        const flags = kid(element, name === 'tr' ? 'trPr' : 'tcPr');
        const deleted = hasFlag(flags, name === 'tr' ? ['del'] : ['cellDel']);
        const inserted = hasFlag(flags, name === 'tr' ? ['ins'] : ['cellIns']);
        if (deleted || inserted) this.cellChange.set(element, deleted ? 'deleted' : 'inserted');
        else {
          // A table inside a row or cell that came or went whole (found on real contracts: a table within a table,
          // on the front page of a lease) came or went with it: its own rows and cells carry no flag of their own.
          for (let outer = element.parentNode as Element | null; outer && outer.nodeType === 1; outer = outer.parentNode as Element | null) {
            const inherited = this.cellChange.get(outer);
            if (inherited) {
              this.cellChange.set(element, inherited);
              break;
            }
          }
        }
        this.convert(element, kind);
        return;
      }
      case 'p':
        this.visitParagraph(element, kind);
        return;
      case 'r':
        this.visitRun(element, kind);
        return;
      case 'footnote':
      case 'endnote':
      case 'comment':
        this.pieces.push({ kind: 'boundary', words: false });
        this.convert(element, kind);
        this.pieces.push({ kind: 'boundary', words: false });
        return;
      default:
        this.convert(element, kind);
    }
  }

  private visitRun(run: Element, kind: ChangeKind | undefined): void {
    let hasContent = false;
    for (const child of elementChildren(run)) {
      if (!isW(child)) {
        hasContent = true;
        continue;
      }
      if (child.localName === 'rPr') {
        this.convert(child, kind); // removes rPrChange and any flags
        continue;
      }
      hasContent = true;
      if (child.localName === 'delText') rename(child, 't');
      else if (child.localName === 'delInstrText') rename(child, 'instrText');
    }
    if (kind) applyChangeStyle(runProperties(run), kind, this.options);
    if (hasContent) {
      // (Not type guards: a failed test must not narrow the element's type away.)
      const isText = (c: Element): boolean => isW(c, 't');
      const content = elementChildren(run).filter((c: Element): boolean => !isW(c, 'rPr'));
      const text = content.filter(isText).map((c) => c.textContent ?? '').join('');
      this.pieces.push({ kind: kind ?? 'unchanged', run, words: text.trim() !== '', plain: content.every(isText) ? text : undefined });
    }
    // Text boxes and other nested content inside the run.
    for (const child of elementChildren(run)) if (!isW(child, 'rPr')) this.convert(child, kind);
  }

  private visitParagraph(paragraph: Element, kind: ChangeKind | undefined): void {
    // Which change, if any, applies to the paragraph mark itself? The marks have been put into one form
    // beforehand (paragraph-marks.ts), so a mark says what it means wherever the paragraph stands.
    const pPr = childW(paragraph, 'pPr');
    let markKind = this.statedMarkKind(paragraph, kind);

    // A table cell exists for exactly as long as its last paragraph mark does. So the last mark of a cell that
    // came or went (itself, or with its row) shows that change, whatever the paragraph's own flag says.
    // (The paragraph may stand in a content control inside its cell.)
    let cell = paragraph.parentNode as Element;
    while (cell && isWord(cell) && ['sdt', 'sdtContent'].includes(cell.localName!) && cell.parentNode) cell = cell.parentNode as Element;
    if (!kind && isWord(cell, 'tc') && markKind !== 'movedFrom' && markKind !== 'movedTo' && this.cellEndOf(cell) === paragraph) {
      // The cell's row: its parent, or further up when the cell sits in a content control (a tick-box cell) or custom XML wrapper.
      let row = cell.parentNode as Element | null;
      while (row && isWord(row) && ['sdt', 'sdtContent', 'customXml'].includes(row.localName!)) row = row.parentNode as Element | null;
      markKind = this.cellChange.get(cell) ?? (row ? this.cellChange.get(row) : undefined) ?? markKind;
    }

    if (pPr) this.convert(pPr, kind);
    if (this.options.deletionBeforeInsertion) this.putDeletionsFirst(paragraph);
    for (const child of elementChildren(paragraph)) if (!isW(child, 'pPr')) this.visit(child, kind);

    // A removed paragraph gives up its automatic number, and shows the number it had.
    if (markKind === 'deleted' || markKind === 'movedFrom') {
      const label = this.oldNumberOf.get(paragraph);
      if (this.options.showOldNumbers && label) this.addOldNumber(paragraph, label, markKind);
      if (this.options.unnumberRemovedParagraphs) this.removeNumbering(paragraph);
    }
    // How the mark itself is shown (as the change, or by a note) is settled once the whole part is read: settleMarks.
    let inBox = false;
    if (kind) {
      let up: Node | null = paragraph.parentNode;
      while (up) {
        if (up.nodeType === 1 && isWord(up as Element, 'txbxContent')) { inBox = true; break; }
        up = up.parentNode;
      }
    }
    this.pieces.push({ kind: markKind ?? 'unchanged', mark: paragraph, words: false, ...(inBox ? { inWholeChangedBox: true } : {}) });
  }
}

/**
 * Count changes in one part, per the definition in PLAN.md: a change is a
 * maximal unbroken stretch, in reading order, of text and paragraph marks of
 * one kind.
 */
function countTokens(tokens: Token[]): Record<ChangeKind, number> {
  const counts: Record<ChangeKind, number> = { inserted: 0, deleted: 0, movedFrom: 0, movedTo: 0 };
  let previous: Token = 'boundary';
  for (const token of tokens) {
    if (token !== previous && token !== 'unchanged' && token !== 'boundary') counts[token]++;
    previous = token;
  }
  return counts;
}

export interface ConvertedPart {
  xml: string;
  counts: Record<ChangeKind, number>;
  formattingChanges: number;
}

/** Convert one Word-markup part (document, header, footer, footnotes, endnotes) from tracked changes to static formatting. */
export function convertPart(xml: string, options: StaticRedlineStyleOptions = DEFAULT_STYLE_OPTIONS, original?: OriginalContext): ConvertedPart {
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  const root = document.documentElement as unknown as Element;
  // Everything up to the conversion needs the tracked changes still in place.
  // First the paragraph marks are put into one form (paragraph-marks.ts): every later step reads them that way.
  settleParagraphMarks(root);
  const numbers = original && original.isMain && options.showOldNumbers ? oldNumbers(root, original) : new Map<Element, string>();
  // Unchanged wording whose container changed (a list taken out of a table) is shown once, under a shaded note (same-words.ts).
  if (original && options.markFormattingChanges) {
    noteLayoutChanges(root, FORMAT_CHANGE_FILL, (paragraph) => {
      const label = numbers.get(paragraph);
      if (label !== undefined) return label !== '';
      // Not known (outside the main text, or the paragraphs could not be lined up with the original's): any list item counts.
      const numId = kid(original.styles.numPr(paragraph), 'numId')?.getAttributeNS(W, 'val');
      return numId !== undefined && numId !== null && numId !== '0';
    });
  }
  // Words that only gained, lost or changed a link are shown once (same-words.ts); the shading follows below.
  if (original?.linkTarget && options.markFormattingChanges) mergeRelinkedWords(root, original.linkTarget);
  if (original) stateLookOfJoinedText(root, original.styles);
  if (original && options.markFormattingChanges) markFormattingChanges(root, original);
  const converter = new PartConverter(options, numbers);
  converter.convert(root, undefined);
  converter.settleMarks();
  return { xml: new XMLSerializer().serializeToString(document), counts: countTokens(converter.tokens), formattingChanges: countShadedStretches(root) };
}
