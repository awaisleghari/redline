/**
 * Producer: what the static redline needs to know about the ORIGINAL document
 * that the tracked-changes file no longer says reliably:
 *   - the formatting each character had (to shade text whose formatting changed);
 *   - the automatic number each paragraph had (to show it on removed clauses).
 *
 * This is the Producer's own reading, written separately from the Checker's.
 */
import { DOMParser } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';

const W = NS.w;
const MC = NS.mc;
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

type El = Element;

export const isWord = (node: Node | null | undefined, name?: string): node is El =>
  !!node && node.nodeType === 1 && (node as El).namespaceURI === W && (name === undefined || (node as El).localName === name);

export function kids(parent: El): El[] {
  const out: El[] = [];
  for (let n = parent.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as El);
  return out;
}

export const kid = (parent: El | undefined, name: string): El | undefined => (parent ? kids(parent).find((c) => isWord(c, name)) : undefined);
const val = (element: El | undefined): string | undefined => element?.getAttributeNS(W, 'val') ?? undefined;
const valOf = (parent: El | undefined, name: string): string | undefined => {
  const v = val(kid(parent, name));
  return v === '' ? undefined : v;
};

export function parse(xml: string): El {
  return new DOMParser().parseFromString(xml, 'application/xml').documentElement as unknown as El;
}

// ---------------------------------------------------------------------------
// Visible formatting
// ---------------------------------------------------------------------------

/** The properties a formatting change is judged on, as bits. */
export const BIT: Record<string, number> = { b: 1, i: 2, u: 4, caps: 8, smallCaps: 16, vanish: 32, strike: 64, dstrike: 128 };

interface Layer {
  set: number;
  on: number;
  hasColor: boolean;
  color?: string;
  hasU: boolean;
  doubleU: boolean;
}

function layerOf(rPr: El | undefined): Layer {
  const layer: Layer = { set: 0, on: 0, hasColor: false, hasU: false, doubleU: false };
  if (!rPr) return layer;
  for (const property of kids(rPr)) {
    if (!isWord(property)) continue;
    const name = property.localName!;
    if (name === 'color') {
      layer.hasColor = true;
      const themed = property.hasAttributeNS ? property.hasAttributeNS(W, 'themeColor') : !!property.getAttributeNS(W, 'themeColor');
      const v = val(property);
      layer.color = themed || !v ? undefined : v.toUpperCase();
      continue;
    }
    if (name === 'u') {
      layer.hasU = true;
      layer.doubleU = val(property) === 'double';
    }
    const bit = BIT[name];
    if (!bit) continue;
    const v = val(property);
    const on = name === 'u' ? v !== 'none' : v === undefined || v === '' || !['0', 'false', 'off'].includes(v);
    layer.set |= bit;
    layer.on = on ? layer.on | bit : layer.on & ~bit;
  }
  return layer;
}

export class StyleSheet {
  private readonly byId = new Map<string, { basedOn?: string; layer: Layer; numPr?: El }>();
  private defaults: Layer = { set: 0, on: 0, hasColor: false, hasU: false, doubleU: false };
  private defaultParagraph: string | undefined;
  private readonly colors = new Set<string>();
  private strikeInSheet = false;
  private doubleUInSheet = false;

  private recordSheetLayer(layer: Layer): void {
    if (layer.color) this.colors.add(layer.color);
    if ((layer.set & BIT.strike!) !== 0 && (layer.on & BIT.strike!) !== 0) this.strikeInSheet = true;
    if (layer.doubleU) this.doubleUInSheet = true;
  }

  constructor(stylesXml: string | undefined) {
    if (!stylesXml) return;
    for (const node of kids(parse(stylesXml))) {
      if (isWord(node, 'docDefaults')) {
        this.defaults = layerOf(kid(kid(node, 'rPrDefault'), 'rPr'));
        this.recordSheetLayer(this.defaults);
      }
      if (!isWord(node, 'style')) continue;
      const id = node.getAttributeNS(W, 'styleId') ?? '';
      const layer = layerOf(kid(node, 'rPr'));
      this.recordSheetLayer(layer);
      this.byId.set(id, { basedOn: valOf(node, 'basedOn'), layer, numPr: kid(kid(node, 'pPr'), 'numPr') });
      const isDefault = node.getAttributeNS(W, 'default');
      if ((node.getAttributeNS(W, 'type') ?? 'paragraph') === 'paragraph' && isDefault && !['0', 'false', 'off'].includes(isDefault)) this.defaultParagraph = id;
    }
  }

  hasColorHex(hex: string): boolean {
    return this.colors.has(hex.toUpperCase());
  }
  get hasStrike(): boolean {
    return this.strikeInSheet;
  }
  get hasDoubleUnderline(): boolean {
    return this.doubleUInSheet;
  }

  private lineage(id: string | undefined): { layer: Layer; numPr?: El }[] {
    const out: { layer: Layer; numPr?: El }[] = [];
    const seen = new Set<string>();
    for (let current = id; current !== undefined && !seen.has(current); ) {
      seen.add(current);
      const style = this.byId.get(current);
      if (!style) break;
      out.push(style);
      current = style.basedOn;
    }
    return out;
  }

  /** Bits for a run: its own properties, then its character style, its paragraph's style, the document defaults. */
  bits(rPr: El | undefined, paragraph: El | undefined): number {
    const paragraphStyle = valOf(kid(paragraph, 'pPr'), 'pStyle') ?? this.defaultParagraph;
    const layers = [layerOf(rPr), ...this.lineage(valOf(rPr, 'rStyle')).map((s) => s.layer), ...this.lineage(paragraphStyle).map((s) => s.layer), this.defaults];
    let known = 0;
    let bits = 0;
    for (const layer of layers) {
      bits |= layer.on & layer.set & ~known;
      known |= layer.set;
    }
    return bits;
  }

  /** Effective color, strike, double-underline, and hidden state resolved through the run -> styles -> defaults cascade. */
  effectiveLook(rPr: El | undefined, paragraph: El | undefined): { color?: string; strike: boolean; doubleUnderline: boolean; hidden: boolean } {
    const paragraphStyle = valOf(kid(paragraph, 'pPr'), 'pStyle') ?? this.defaultParagraph;
    const layers = [layerOf(rPr), ...this.lineage(valOf(rPr, 'rStyle')).map((s) => s.layer), ...this.lineage(paragraphStyle).map((s) => s.layer), this.defaults];
    let known = 0;
    let bits = 0;
    let colorKnown = false;
    let color: string | undefined;
    let uKnown = false;
    let doubleUnderline = false;
    for (const layer of layers) {
      bits |= layer.on & layer.set & ~known;
      known |= layer.set;
      if (!colorKnown && layer.hasColor) {
        colorKnown = true;
        color = layer.color;
      }
      if (!uKnown && layer.hasU) {
        uKnown = true;
        doubleUnderline = layer.doubleU;
      }
    }
    return { color, strike: (bits & BIT.strike!) !== 0, doubleUnderline, hidden: (bits & BIT.vanish!) !== 0 };
  }

  /** A paragraph's numbering: numId and ilvl inherited separately across direct properties and style chain. */
  numPr(paragraph: El): El | undefined {
    const pPr = kid(paragraph, 'pPr');
    const own = kid(pPr, 'numPr');
    const candidates: El[] = [];
    if (own) candidates.push(own);
    for (const s of this.lineage(valOf(pPr, 'pStyle') ?? this.defaultParagraph)) {
      if (s.numPr) candidates.push(s.numPr);
    }
    let numIdEl: El | undefined;
    let ilvlEl: El | undefined;
    let numIdFrom: El | undefined;
    let ilvlFrom: El | undefined;
    for (const np of candidates) {
      if (!numIdEl) {
        const el = kid(np, 'numId');
        if (el) {
          numIdEl = el;
          numIdFrom = np;
        }
      }
      if (!ilvlEl) {
        const el = kid(np, 'ilvl');
        if (el) {
          ilvlEl = el;
          ilvlFrom = np;
        }
      }
      if (numIdEl && ilvlEl) break;
    }
    if (!numIdEl) return own ?? undefined;
    if (numIdFrom === ilvlFrom || !ilvlEl) return numIdFrom;
    const doc = numIdEl.ownerDocument!;
    const merged = doc.createElementNS(W, 'w:numPr');
    merged.appendChild(ilvlEl.cloneNode(true));
    merged.appendChild(numIdEl.cloneNode(true));
    return merged;
  }
}

/** A text element's characters as Word shows them (outer whitespace dropped unless preserved). */
export function shownText(element: El): string {
  const raw = element.textContent ?? '';
  return keepsSpace(element) ? raw : raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
}

/**
 * Whether white space in an element is kept: xml:space on the element itself or, failing that, on the
 * nearest element around it that sets it (some programs set it once for the whole document).
 */
export function keepsSpace(element: El): boolean {
  for (let node: El | null = element; node && node.nodeType === 1; node = node.parentNode as El | null) {
    const setting = node.getAttributeNS(XML_NS, 'space');
    if (setting) return setting === 'preserve';
  }
  return false;
}

function nearestParagraph(node: El): El | undefined {
  for (let n: Node | null = node.parentNode; n; n = n.parentNode) if (isWord(n, 'p')) return n;
  return undefined;
}

export interface TextStream {
  text: string;
  /** Formatting bits, one per character of `text`. */
  bits: number[];
  /** Where each character links to ('' when it is not part of a link): see linkKey. */
  links: string[];
}

/** Looks up where a relationship of one part points. */
export type LinkResolver = (relationshipId: string) => string | undefined;

/** The targets of a part's relationships, from its .rels file. */
export function relationshipTargets(relsXml: string | undefined): LinkResolver {
  const targets = new Map<string, string>();
  if (relsXml) {
    for (const relationship of kids(parse(relsXml))) {
      const id = relationship.getAttribute('Id');
      if (id) targets.set(id, `${relationship.getAttribute('TargetMode') === 'External' ? 'outside' : 'inside'}:${relationship.getAttribute('Target') ?? ''}`);
    }
  }
  return (id) => targets.get(id);
}

const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** Where a link element (w:hyperlink) points: its bookmark and its address. */
export function linkKeyOf(hyperlink: El, resolve: LinkResolver): string {
  const id = hyperlink.getAttributeNS(RELATIONSHIPS_NS, 'id');
  return `${hyperlink.getAttributeNS(W, 'anchor') ?? ''}|${(id && resolve(id)) || ''}`;
}

/** Where a run's text links to: the link it sits in, or '' when it sits in none. */
export function linkKey(run: El, resolve: LinkResolver): string {
  for (let n: Node | null = run.parentNode; n && !isWord(n, 'p'); n = n.parentNode) if (isWord(n, 'hyperlink')) return linkKeyOf(n, resolve);
  return '';
}

/** Every character of Word text under `root`, in order, with its formatting. For a document without tracked changes. */
export function plainStream(root: El, styles: StyleSheet, resolve: LinkResolver = () => undefined): TextStream {
  const stream: TextStream = { text: '', bits: [], links: [] };
  const runs = root.getElementsByTagNameNS(W, 'r');
  for (let i = 0; i < runs.length; i++) {
    const run = runs.item(i) as El;
    const bits = styles.bits(kid(run, 'rPr'), nearestParagraph(run));
    const link = linkKey(run, resolve);
    for (const child of kids(run)) {
      if (!isWord(child, 't') && !isWord(child, 'delText')) continue;
      const text = shownText(child);
      stream.text += text;
      for (let k = 0; k < text.length; k++) {
        stream.bits.push(bits);
        stream.links.push(link);
      }
    }
  }
  return stream;
}

// ---------------------------------------------------------------------------
// Automatic numbers
// ---------------------------------------------------------------------------

interface LevelDef {
  start: number;
  format: string;
  text: string;
  restart?: number;
}

function levelDef(lvl: El, inherit?: LevelDef): LevelDef {
  const start = valOf(lvl, 'start');
  const restart = valOf(lvl, 'lvlRestart');
  return {
    start: start === undefined ? (inherit?.start ?? 1) : parseInt(start, 10),
    format: valOf(lvl, 'numFmt') ?? inherit?.format ?? 'decimal',
    text: val(kid(lvl, 'lvlText')) ?? inherit?.text ?? '',
    restart: restart === undefined ? inherit?.restart : parseInt(restart, 10),
  };
}

const ROMAN: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];

function formatOrdinal(n: number): string {
  if (n < 0) return String(n);
  const mod100 = n % 100;
  const suffix = mod100 >= 11 && mod100 <= 13 ? 'th' : n % 10 === 1 ? 'st' : n % 10 === 2 ? 'nd' : n % 10 === 3 ? 'rd' : 'th';
  return `${n}${suffix}`;
}

const ONES_WORD = ['Zero', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten', 'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
const TENS_WORD = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
const ONES_ORD = ['Zeroth', 'First', 'Second', 'Third', 'Fourth', 'Fifth', 'Sixth', 'Seventh', 'Eighth', 'Ninth', 'Tenth', 'Eleventh', 'Twelfth', 'Thirteenth', 'Fourteenth', 'Fifteenth', 'Sixteenth', 'Seventeenth', 'Eighteenth', 'Nineteenth'];
const TENS_ORD = ['', '', 'Twentieth', 'Thirtieth', 'Fortieth', 'Fiftieth', 'Sixtieth', 'Seventieth', 'Eightieth', 'Ninetieth'];

function formatCardinalText(n: number): string {
  if (n < 0) return `Minus ${formatCardinalText(-n)}`;
  if (n < 20) return ONES_WORD[n]!;
  if (n < 100) return n % 10 === 0 ? TENS_WORD[Math.floor(n / 10)]! : `${TENS_WORD[Math.floor(n / 10)]}-${ONES_WORD[n % 10]}`;
  if (n < 1000) {
    const head = `${ONES_WORD[Math.floor(n / 100)]} Hundred`;
    return n % 100 === 0 ? head : `${head} ${formatCardinalText(n % 100)}`;
  }
  if (n < 1_000_000) {
    const head = `${formatCardinalText(Math.floor(n / 1000))} Thousand`;
    return n % 1000 === 0 ? head : `${head} ${formatCardinalText(n % 1000)}`;
  }
  return String(n);
}

function formatOrdinalText(n: number): string {
  if (n < 0) return formatOrdinal(n);
  if (n < 20) return ONES_ORD[n]!;
  if (n < 100) return n % 10 === 0 ? TENS_ORD[Math.floor(n / 10)]! : `${TENS_WORD[Math.floor(n / 10)]}-${ONES_ORD[n % 10]}`;
  if (n < 1000) {
    const head = `${formatCardinalText(Math.floor(n / 100))} Hundred`;
    return n % 100 === 0 ? `${head}th` : `${head} ${formatOrdinalText(n % 100)}`;
  }
  if (n < 1_000_000) {
    const head = `${formatCardinalText(Math.floor(n / 1000))} Thousand`;
    return n % 1000 === 0 ? `${head}th` : `${head} ${formatOrdinalText(n % 1000)}`;
  }
  return formatOrdinal(n);
}

function render(n: number, format: string): string | null {
  const alpha = (base: number): string => (n < 1 ? '' : String.fromCharCode(base + ((n - 1) % 26)).repeat(1 + Math.floor((n - 1) / 26)));
  const roman = (): string => {
    if (n < 1 || n > 3999) return '';
    let rest = n;
    let out = '';
    for (const [size, symbol] of ROMAN) for (; rest >= size; rest -= size) out += symbol;
    return out;
  };
  if (format === 'decimal') return `${n}`;
  if (format === 'decimalZero') return n < 10 ? `0${n}` : `${n}`;
  if (format === 'lowerLetter') return alpha(97);
  if (format === 'upperLetter') return alpha(65);
  if (format === 'lowerRoman') return roman();
  if (format === 'upperRoman') return roman().toUpperCase();
  if (format === 'ordinal') return formatOrdinal(n);
  if (format === 'cardinalText') return formatCardinalText(n);
  if (format === 'ordinalText') return formatOrdinalText(n);
  if (format === 'none') return '';
  return null;
}

/** Works out automatic paragraph numbers the way Word counts them. Bullets and unsupported formats give ''. */
export class NumberCounter {
  private readonly abstract = new Map<string, Map<number, LevelDef>>();
  private readonly instances = new Map<string, { abstractId: string; levels: Map<number, LevelDef>; startAt: Map<number, number> }>();
  private readonly state = new Map<string, (number | undefined)[]>();
  private readonly used = new Set<string>();

  constructor(numberingXml: string | undefined) {
    if (!numberingXml) return;
    const all = kids(parse(numberingXml));
    for (const node of all) {
      if (!isWord(node, 'abstractNum')) continue;
      const levels = new Map<number, LevelDef>();
      for (const lvl of kids(node)) if (isWord(lvl, 'lvl')) levels.set(parseInt(lvl.getAttributeNS(W, 'ilvl') ?? '0', 10), levelDef(lvl));
      this.abstract.set(node.getAttributeNS(W, 'abstractNumId') ?? '', levels);
    }
    for (const node of all) {
      if (!isWord(node, 'num')) continue;
      const abstractId = valOf(node, 'abstractNumId') ?? '';
      const levels = new Map(this.abstract.get(abstractId) ?? []);
      const startAt = new Map<number, number>();
      for (const override of kids(node)) {
        if (!isWord(override, 'lvlOverride')) continue;
        const ilvl = parseInt(override.getAttributeNS(W, 'ilvl') ?? '0', 10);
        const lvl = kid(override, 'lvl');
        if (lvl) levels.set(ilvl, levelDef(lvl, levels.get(ilvl)));
        const startOverride = valOf(override, 'startOverride');
        if (startOverride !== undefined) startAt.set(ilvl, parseInt(startOverride, 10));
      }
      this.instances.set(node.getAttributeNS(W, 'numId') ?? '', { abstractId, levels, startAt });
    }
  }

  label(numPr: El | undefined): string {
    const numId = valOf(numPr, 'numId');
    if (!numId || numId === '0') return '';
    const instance = this.instances.get(numId);
    if (!instance) return '';
    const ilvl = parseInt(valOf(numPr, 'ilvl') ?? '0', 10);
    const counters = this.state.get(instance.abstractId) ?? [];
    this.state.set(instance.abstractId, counters);
    if (!this.used.has(numId)) {
      this.used.add(numId);
      instance.startAt.forEach((start, level) => {
        counters[level] = start - 1;
        for (let d = level + 1; d < counters.length; d++) counters[d] = undefined;
      });
    }
    const level = instance.levels.get(ilvl);
    if (!level) return '';
    for (let s = 0; s < ilvl; s++) counters[s] ??= instance.levels.get(s)?.start ?? 1;
    counters[ilvl] = (counters[ilvl] ?? level.start - 1) + 1;
    for (let d = ilvl + 1; d < counters.length; d++) {
      const restart = instance.levels.get(d)?.restart;
      if (restart === undefined || (restart !== 0 && ilvl < restart)) counters[d] = undefined;
    }
    if (level.format === 'bullet' || level.format === 'none') return '';
    let ok = true;
    const label = level.text.replace(/%(\d)/g, (_match, digit: string) => {
      const index = parseInt(digit, 10) - 1;
      const piece = render(counters[index] ?? instance.levels.get(index)?.start ?? 1, instance.levels.get(index)?.format ?? 'decimal');
      if (piece === null) ok = false;
      return piece ?? '';
    });
    return ok ? label : '';
  }
}

/**
 * Paragraphs in the order their numbers are counted: a paragraph's own text
 * boxes first, then the paragraph itself.
 */
export function paragraphsInCountingOrder(root: El, include: (paragraph: El) => boolean = () => true, enter: (element: El) => boolean = () => true): El[] {
  const out: El[] = [];
  const walk = (element: El): void => {
    for (const child of kids(element)) {
      if (!enter(child)) continue;
      walk(child);
      if (isWord(child, 'p') && include(child)) out.push(child);
    }
  };
  walk(root);
  return out;
}

export interface OriginalInfo {
  /** Text and formatting of each unit of the original: the body, each header and footer, each footnote and endnote. */
  streams: { kind: string; stream: TextStream; used: boolean }[];
  /** The automatic number of each body paragraph of the original, in counting order ('' when not numbered). */
  bodyNumbers: string[];
}

/** Units of a part: the whole part, or each note of a notes part. */
export function unitsOf(root: El): El[] {
  if (root.localName === 'footnotes' || root.localName === 'endnotes') return kids(root).filter((c) => isWord(c, 'footnote') || isWord(c, 'endnote'));
  return [root];
}

export function readOriginal(parts: { xml: string; isMain: boolean; rels?: string }[], stylesXml: string | undefined, numberingXml: string | undefined): OriginalInfo {
  const styles = new StyleSheet(stylesXml);
  const info: OriginalInfo = { streams: [], bodyNumbers: [] };
  for (const part of parts) {
    const root = parse(part.xml);
    for (const unit of unitsOf(root)) info.streams.push({ kind: root.localName!, stream: plainStream(unit, styles, relationshipTargets(part.rels)), used: false });
    if (part.isMain) {
      const counter = new NumberCounter(numberingXml);
      // A text box is stored twice (a modern form and a legacy one, mc:Choice and mc:Fallback) and shown once: only
      // the first form takes numbers (found on a real contract: a numbered list running through a text box and on
      // into the main text, where every later clause was counted two too high).
      const inFallback = (paragraph: El): boolean => {
        for (let up = paragraph.parentNode as El | null; up && up.nodeType === 1; up = up.parentNode as El | null) {
          // Any form but the first (there may be several mc:Choice forms before the mc:Fallback).
          const holder = up.parentNode as El | null;
          if (up.namespaceURI === MC && holder && holder.namespaceURI === MC && holder.localName === 'AlternateContent' && kids(holder).find((c) => c.namespaceURI === MC) !== up) return true;
        }
        return false;
      };
      info.bodyNumbers = paragraphsInCountingOrder(root).map((paragraph) => (inFallback(paragraph) ? '' : counter.label(styles.numPr(paragraph))));
    }
  }
  return info;
}
