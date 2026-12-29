/**
 * The Checker's own reading of character formatting: what a reader would see
 * for a piece of text (bold, italic, underlined, capitals, hidden), resolved
 * through the document's styles; and, for a static redline, which kind of
 * change a piece of text is marked as.
 */
import { NS } from '../common/namespaces';
import type { DocxPackage } from './package';
import { attribute, child, is, type XmlElement } from './xml';

const W = NS.w;

/** One bit per property a reader can see. */
export const FORMAT = { bold: 1, italic: 2, underline: 4, caps: 8, smallCaps: 16, hidden: 32, strike: 64, doubleStrike: 128 } as const;
/** All formatting bits together. */
export const FORMAT_MASK = 255;
export type FormatBits = number;

export const FORMAT_NAMES: [number, string][] = [
  [FORMAT.bold, 'bold'],
  [FORMAT.italic, 'italic'],
  [FORMAT.underline, 'underline'],
  [FORMAT.caps, 'capitals'],
  [FORMAT.smallCaps, 'small capitals'],
  [FORMAT.hidden, 'hidden text'],
  [FORMAT.strike, 'struck through'],
  [FORMAT.doubleStrike, 'double struck through'],
];

/** "bold, italic" for a set of bits; "plain" for none. */
export function describeFormat(bits: FormatBits): string {
  const names = FORMAT_NAMES.filter(([bit]) => bits & bit).map(([, name]) => name);
  return names.length > 0 ? names.join(', ') : 'plain';
}

const PROPERTY: Record<string, number> = { b: FORMAT.bold, i: FORMAT.italic, u: FORMAT.underline, caps: FORMAT.caps, smallCaps: FORMAT.smallCaps, vanish: FORMAT.hidden, strike: FORMAT.strike, dstrike: FORMAT.doubleStrike };

/** Is an on/off property element switched on? (No value means on.) */
export function isOn(element: XmlElement): boolean {
  const value = attribute(element, W, 'val');
  if (element.name === 'u') return value !== 'none';
  return value === undefined || !['0', 'false', 'off'].includes(value.toLowerCase());
}

/** What one set of run properties says explicitly: which properties it sets, and to what. */
interface Stated {
  mask: number;
  value: number;
  hasColor: boolean;
  color?: string;
  hasU: boolean;
  doubleU: boolean;
}

function stated(rPr: XmlElement | undefined): Stated {
  let mask = 0;
  let value = 0;
  let hasColor = false;
  let color: string | undefined;
  let hasU = false;
  let doubleU = false;
  for (const property of rPr?.children ?? []) {
    if (property.ns !== W) continue;
    if (property.name === 'color') {
      hasColor = true;
      const themed = attribute(property, W, 'themeColor') !== undefined;
      const v = attribute(property, W, 'val');
      color = themed || !v ? undefined : v.toUpperCase();
      continue;
    }
    if (property.name === 'u') {
      hasU = true;
      doubleU = attribute(property, W, 'val') === 'double';
    }
    const bit = PROPERTY[property.name];
    if (!bit) continue;
    mask |= bit;
    if (isOn(property)) value |= bit;
    else value &= ~bit;
  }
  return { mask, value, hasColor, color, hasU, doubleU };
}

interface Style {
  type: string;
  basedOn?: string;
  stated: Stated;
  numbering?: XmlElement;
  /** Whether the style sets a tab stop that draws a leader (dots, a line). */
  leader: boolean;
  /** The type size the style itself states, in half-points. */
  size?: number;
  /** The style's own definition. */
  element: XmlElement;
  /** The name the style is listed under. */
  name: string;
}

/** Whether paragraph properties set a tab stop that draws a leader. */
function setsLeader(pPr: XmlElement | undefined): boolean {
  const tabs = pPr && child(pPr, W, 'tabs');
  return !!tabs && tabs.children.some((tab) => is(tab, W, 'tab') && !['none', undefined].includes(attribute(tab, W, 'leader')));
}

/** The name a style definition is listed under, as programs compare names: without regard to case. */
function nameOf(style: XmlElement): string {
  const name = child(style, W, 'name');
  return ((name && attribute(name, W, 'val')) ?? '').trim().toLowerCase();
}

export class Styles {
  private readonly styles = new Map<string, Style>();
  /** Every style definition in the style sheet, in order: its id and its name. */
  private readonly definitions: { id: string; name: string }[] = [];
  private defaults: Stated = { mask: 0, value: 0, hasColor: false, hasU: false, doubleU: false };
  private defaultParagraphStyle: string | undefined;

  constructor(pkg: DocxPackage, mainPart: string) {
    const partName = pkg.relationshipsOfType(mainPart, 'styles')[0]?.partName;
    if (!partName || !pkg.has(partName)) return;
    for (const node of pkg.xml(partName).children) {
      if (is(node, W, 'docDefaults')) {
        const rPrDefault = child(node, W, 'rPrDefault');
        this.defaults = stated(rPrDefault && child(rPrDefault, W, 'rPr'));
      } else if (is(node, W, 'style')) {
        const id = attribute(node, W, 'styleId') ?? '';
        const type = attribute(node, W, 'type') ?? 'paragraph';
        const basedOn = child(node, W, 'basedOn');
        const pPr = child(node, W, 'pPr');
        const rPr = child(node, W, 'rPr');
        const size = rPr && child(rPr, W, 'sz');
        this.definitions.push({ id, name: nameOf(node) });
        this.styles.set(id, {
          type,
          basedOn: basedOn && attribute(basedOn, W, 'val'),
          stated: stated(child(node, W, 'rPr')),
          numbering: pPr && child(pPr, W, 'numPr'),
          leader: setsLeader(pPr),
          size: size ? Number(attribute(size, W, 'val')) : undefined,
          element: node,
          name: nameOf(node),
        });
        const isDefault = attribute(node, W, 'default');
        if (type === 'paragraph' && isDefault !== undefined && !['0', 'false', 'off'].includes(isDefault)) this.defaultParagraphStyle = id;
      }
    }
  }

  /** Does the document's own style sheet define this style? */
  defines(id: string): boolean {
    return this.styles.has(id);
  }

  /** The type size this style itself states (not one it inherits), in half-points. */
  sizeStatedBy(id: string): number | undefined {
    return this.styles.get(id)?.size;
  }

  /**
   * Is this style defined once, under a name no other style has? Of two definitions with one id, or two styles
   * with one name, programs do not agree on which one counts.
   */
  definedUnambiguously(id: string): boolean {
    const name = this.styles.get(id)?.name;
    return !!name && this.definitions.filter((one) => one.id === id).length === 1 && this.definitions.filter((one) => one.name === name).length === 1;
  }

  /** The definition of this style, as the style sheet writes it. */
  definitionOf(id: string): XmlElement | undefined {
    return this.styles.get(id)?.element;
  }

  /** A style and everything it is based on, nearest first. */
  private chain(id: string | undefined): Style[] {
    const result: Style[] = [];
    const seen = new Set<string>();
    while (id !== undefined && !seen.has(id)) {
      seen.add(id);
      const style = this.styles.get(id);
      if (!style) break;
      result.push(style);
      id = style.basedOn;
    }
    return result;
  }

  /**
   * The formatting a reader sees for a run: its own properties first, then its
   * character style, then its paragraph's style, then the document defaults.
   */
  formatOf(runProperties: XmlElement | undefined, paragraphStyle: string | undefined): FormatBits {
    const characterStyle = runProperties && child(runProperties, W, 'rStyle');
    const layers: Stated[] = [
      stated(runProperties),
      ...this.chain(characterStyle && attribute(characterStyle, W, 'val')).map((s) => s.stated),
      ...this.chain(paragraphStyle ?? this.defaultParagraphStyle).map((s) => s.stated),
      this.defaults,
    ];
    let decided = 0;
    let bits = 0;
    for (const layer of layers) {
      const fresh = layer.mask & ~decided;
      bits |= layer.value & fresh;
      decided |= layer.mask;
    }
    return bits;
  }

  /** Resolved effective color, strike, double-underline, and hidden state for a run through styles and defaults. */
  effectiveLook(runProperties: XmlElement | undefined, paragraphStyle: string | undefined): { color?: string; strike: boolean; doubleUnderline: boolean; hidden: boolean } {
    const characterStyle = runProperties && child(runProperties, W, 'rStyle');
    const layers: Stated[] = [
      stated(runProperties),
      ...this.chain(characterStyle && attribute(characterStyle, W, 'val')).map((s) => s.stated),
      ...this.chain(paragraphStyle ?? this.defaultParagraphStyle).map((s) => s.stated),
      this.defaults,
    ];
    let decided = 0;
    let bits = 0;
    let colorDecided = false;
    let color: string | undefined;
    let uDecided = false;
    let doubleUnderline = false;
    for (const layer of layers) {
      const fresh = layer.mask & ~decided;
      bits |= layer.value & fresh;
      decided |= layer.mask;
      if (!colorDecided && layer.hasColor) {
        colorDecided = true;
        color = layer.color;
      }
      if (!uDecided && layer.hasU) {
        uDecided = true;
        doubleUnderline = layer.doubleU;
      }
    }
    return { color, strike: (bits & FORMAT.strike) !== 0, doubleUnderline, hidden: (bits & FORMAT.hidden) !== 0 };
  }

  /** The numbering a paragraph has: numId and ilvl inherited separately across direct properties and style chain. Undefined when it has none. */
  numberingOf(paragraphProperties: XmlElement | undefined): XmlElement | undefined {
    const direct = paragraphProperties && child(paragraphProperties, W, 'numPr');
    const style = paragraphProperties && child(paragraphProperties, W, 'pStyle');
    const candidates: XmlElement[] = [];
    if (direct) candidates.push(direct);
    for (const s of this.chain((style && attribute(style, W, 'val')) ?? this.defaultParagraphStyle)) {
      if (s.numbering) candidates.push(s.numbering);
    }
    if (candidates.length === 0) return undefined;
    let numIdEl: XmlElement | undefined;
    let ilvlEl: XmlElement | undefined;
    let numIdFrom: XmlElement | undefined;
    let ilvlFrom: XmlElement | undefined;
    for (const np of candidates) {
      if (!numIdEl) {
        const el = child(np, W, 'numId');
        if (el) {
          numIdEl = el;
          numIdFrom = np;
        }
      }
      if (!ilvlEl) {
        const el = child(np, W, 'ilvl');
        if (el) {
          ilvlEl = el;
          ilvlFrom = np;
        }
      }
      if (numIdEl && ilvlEl) break;
    }
    if (!numIdEl) return direct ?? undefined;
    if (numIdFrom === ilvlFrom || !ilvlEl) return numIdFrom;
    return {
      ns: W,
      name: 'numPr',
      attributes: new Map(),
      children: [ilvlEl, numIdEl],
      text: '',
      preserveSpace: false,
    };
  }

  /** Whether a tab in this paragraph may draw a leader: one of its own tab stops, or one of its style's, has a leader. */
  hasLeaderTab(paragraphProperties: XmlElement | undefined): boolean {
    if (setsLeader(paragraphProperties)) return true;
    const style = paragraphProperties && child(paragraphProperties, W, 'pStyle');
    return this.chain((style && attribute(style, W, 'val')) ?? this.defaultParagraphStyle).some((s) => s.leader);
  }
}

export type StaticKind = 'inserted' | 'deleted' | 'movedFrom' | 'movedTo';

/**
 * The colour of inserted text. Blue, unless one of the two documents itself contains text formatted
 * blue with a double underline: a reader could not then tell the document's own text from an insertion,
 * so the redline must use the alternative (a dark magenta) and say so in its legend (owner's decision,
 * 2026-11-24).
 */
export const INSERTED_COLOUR = { standard: '0000FF', alternative: 'AA00AA' } as const;

/**
 * The colour of deleted text, on the same rule (owner's rule for insertions, applied to deletions; found on a real
 * contract whose own text held a paragraph mark formatted red and struck through): red, unless one of the two
 * documents itself contains text formatted red with a strikethrough. Then deletions are shown in a dark orange,
 * and the legend says so.
 */
export const DELETED_COLOUR = { standard: 'FF0000', alternative: 'C55A11' } as const;

/** The colours a static redline shows insertions and deletions in. */
export interface ChangeColours {
  inserted: string;
  deleted: string;
}
export const STANDARD_COLOURS: ChangeColours = { inserted: INSERTED_COLOUR.standard, deleted: DELETED_COLOUR.standard };

const CHANGE_RECORDS = new Set(['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'tcPrChange', 'trPrChange', 'tblGridChange', 'numberingChange']);
const shownTextOf = (element: XmlElement): string => (element.preserveSpace ? element.text : element.text.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, ''));

/** Whether a document's own text or paragraph marks carry the standard look of the given kind of change. */
function usesLook(root: XmlElement, kind: StaticKind, styles?: Styles): boolean {
  const walk = (element: XmlElement, paragraphStyle: string | undefined): boolean => {
    if (element.ns === W && CHANGE_RECORDS.has(element.name)) return false;
    if (is(element, W, 'p')) {
      const pPr = child(element, W, 'pPr');
      if (pPr && staticKindOf(child(pPr, W, 'rPr'), STANDARD_COLOURS) === kind) return true;
      const pStyle = pPr && child(pPr, W, 'pStyle');
      const nextStyle = pStyle ? attribute(pStyle, W, 'val') : undefined;
      return element.children.some((c) => c !== pPr && walk(c, nextStyle));
    }
    if (is(element, W, 'pPr')) return staticKindOf(child(element, W, 'rPr'), STANDARD_COLOURS) === kind;
    if (is(element, W, 'r')) {
      const rPr = child(element, W, 'rPr');
      const content = element.children.filter((c) => c !== rPr);
      if (content.length > 0) {
        if (staticKindOf(rPr, STANDARD_COLOURS) === kind) return true;
        if (styles) {
          const hasVisible = content.some((c) => !is(c, W, 'lastRenderedPageBreak') && (!(c.ns === W && (c.name === 't' || c.name === 'delText')) || shownTextOf(c) !== ''));
          if (hasVisible) {
            const look = styles.effectiveLook(rPr, paragraphStyle);
            if (!look.hidden && (kind === 'deleted' ? look.color === DELETED_COLOUR.standard && look.strike : look.color === INSERTED_COLOUR.standard && look.doubleUnderline)) return true;
          }
        }
      }
      return content.some((c) => walk(c, paragraphStyle));
    }
    return element.children.some((c) => walk(c, paragraphStyle));
  };
  return walk(root, undefined);
}
/** Whether a document's own text or paragraph marks carry the standard look of an insertion. */
export const usesInsertionLook = (root: XmlElement, styles?: Styles): boolean => usesLook(root, 'inserted', styles);
/** Whether a document's own text or paragraph marks carry the standard look of a deletion. */
export const usesDeletionLook = (root: XmlElement, styles?: Styles): boolean => usesLook(root, 'deleted', styles);

/**
 * Which change, if any, a set of run properties marks in a static redline,
 * per the style spec in PLAN.md. Read from the formatting alone.
 */
export function staticKindOf(rPr: XmlElement | undefined, colours: ChangeColours = STANDARD_COLOURS): StaticKind | undefined {
  if (!rPr) return undefined;
  const colorElement = child(rPr, W, 'color');
  // A theme colour takes precedence over the stated one in Word, so the text would not show in the change colour.
  const themed = !!colorElement && attribute(colorElement, W, 'themeColor') !== undefined;
  const color = themed ? undefined : (colorElement && attribute(colorElement, W, 'val'))?.toUpperCase();
  const on = (name: string): boolean => {
    const element = child(rPr, W, name);
    return !!element && isOn(element);
  };
  const underline = child(rPr, W, 'u');
  const doubleUnderline = !!underline && attribute(underline, W, 'val') === 'double';
  if (color === colours.deleted && on('strike')) return 'deleted';
  if (color === '008000' && on('dstrike')) return 'movedFrom';
  if (color === colours.inserted && doubleUnderline) return 'inserted';
  if (color === '008000' && doubleUnderline) return 'movedTo';
  return undefined;
}
