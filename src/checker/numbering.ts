/**
 * The Checker's own working-out of automatic paragraph numbers ("7.3", "(c)"),
 * from the numbering definitions in a Word file. Written separately from the
 * Producer's.
 *
 * Supported number formats: decimal, decimal with leading zero, lower and upper
 * letters, lower and upper roman. Bullets and unsupported formats give no label.
 */
import { NS } from '../common/namespaces';
import type { DocxPackage } from './package';
import { attribute, child, is, type XmlElement } from './xml';

const W = NS.w;

interface Level {
  start: number;
  format: string;
  text: string;
  /** Restart after a level this shallow or shallower appears (undefined: the normal rule). */
  restartAfter?: number;
}

const value = (parent: XmlElement | undefined, name: string): string | undefined => {
  const element = parent && child(parent, W, name);
  return element ? attribute(element, W, 'val') : undefined;
};

function readLevel(lvl: XmlElement, base?: Level): Level {
  const start = value(lvl, 'start');
  const restart = value(lvl, 'lvlRestart');
  return {
    start: start !== undefined ? Number(start) : (base?.start ?? 1),
    format: value(lvl, 'numFmt') ?? base?.format ?? 'decimal',
    text: value(lvl, 'lvlText') ?? base?.text ?? '',
    restartAfter: restart !== undefined ? Number(restart) : base?.restartAfter,
  };
}

function letters(n: number, upper: boolean): string {
  if (n < 1) return '';
  const letter = String.fromCharCode((upper ? 65 : 97) + ((n - 1) % 26));
  return letter.repeat(Math.floor((n - 1) / 26) + 1);
}

function roman(n: number, upper: boolean): string {
  if (n < 1 || n > 3999) return '';
  const table: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let out = '';
  for (const [size, symbol] of table) {
    while (n >= size) {
      out += symbol;
      n -= size;
    }
  }
  return upper ? out.toUpperCase() : out;
}

function ordinalSuffix(n: number): string {
  const mod100 = n % 100;
  if (mod100 >= 11 && mod100 <= 13) return 'th';
  const mod10 = n % 10;
  if (mod10 === 1) return 'st';
  if (mod10 === 2) return 'nd';
  if (mod10 === 3) return 'rd';
  return 'th';
}

const CARDINAL_SMALL = [
  'Zero', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine',
  'Ten', 'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen',
];
const CARDINAL_TENS = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
const ORDINAL_SMALL = [
  'Zeroth', 'First', 'Second', 'Third', 'Fourth', 'Fifth', 'Sixth', 'Seventh', 'Eighth', 'Ninth',
  'Tenth', 'Eleventh', 'Twelfth', 'Thirteenth', 'Fourteenth', 'Fifteenth', 'Sixteenth', 'Seventeenth', 'Eighteenth', 'Nineteenth',
];
const ORDINAL_TENS = ['', '', 'Twentieth', 'Thirtieth', 'Fortieth', 'Fiftieth', 'Sixtieth', 'Seventieth', 'Eightieth', 'Ninetieth'];

function cardinalWords(n: number): string {
  if (n < 0) return `Minus ${cardinalWords(-n)}`;
  if (n < 20) return CARDINAL_SMALL[n]!;
  if (n < 100) {
    const rest = n % 10;
    const tens = CARDINAL_TENS[Math.floor(n / 10)]!;
    return rest === 0 ? tens : `${tens}-${CARDINAL_SMALL[rest]!}`;
  }
  if (n < 1000) {
    const rest = n % 100;
    const head = `${CARDINAL_SMALL[Math.floor(n / 100)]!} Hundred`;
    return rest === 0 ? head : `${head} ${cardinalWords(rest)}`;
  }
  if (n < 1_000_000) {
    const rest = n % 1000;
    const head = `${cardinalWords(Math.floor(n / 1000))} Thousand`;
    return rest === 0 ? head : `${head} ${cardinalWords(rest)}`;
  }
  return String(n);
}

function ordinalWords(n: number): string {
  if (n < 0) return `${n}${ordinalSuffix(Math.abs(n))}`;
  if (n < 20) return ORDINAL_SMALL[n]!;
  if (n < 100) {
    const rest = n % 10;
    const idx = Math.floor(n / 10);
    return rest === 0 ? ORDINAL_TENS[idx]! : `${CARDINAL_TENS[idx]!}-${ORDINAL_SMALL[rest]!}`;
  }
  if (n < 1000) {
    const rest = n % 100;
    const head = `${CARDINAL_SMALL[Math.floor(n / 100)]!} Hundred`;
    return rest === 0 ? `${head}th` : `${head} ${ordinalWords(rest)}`;
  }
  if (n < 1_000_000) {
    const rest = n % 1000;
    const head = `${cardinalWords(Math.floor(n / 1000))} Thousand`;
    return rest === 0 ? `${head}th` : `${head} ${ordinalWords(rest)}`;
  }
  return `${n}${ordinalSuffix(n)}`;
}

/** A number in a given format, or undefined if the format is not supported. */
function formatNumber(n: number, format: string): string | undefined {
  switch (format) {
    case 'decimal':
      return String(n);
    case 'decimalZero':
      return n < 10 ? `0${n}` : String(n);
    case 'lowerLetter':
      return letters(n, false);
    case 'upperLetter':
      return letters(n, true);
    case 'lowerRoman':
      return roman(n, false);
    case 'upperRoman':
      return roman(n, true);
    case 'ordinal':
      return n < 0 ? String(n) : `${n}${ordinalSuffix(n)}`;
    case 'cardinalText':
      return cardinalWords(n);
    case 'ordinalText':
      return ordinalWords(n);
    case 'none':
      return '';
    default:
      return undefined;
  }
}

export class Numbering {
  /** abstractNumId -> its levels. */
  private readonly definitions = new Map<string, Map<number, Level>>();
  /** numId -> the definition it uses, with any per-list overrides applied. */
  private readonly lists = new Map<string, { definition: string; levels: Map<number, Level>; restarts: Map<number, number> }>();
  /** Running counters, per definition (lists that share a definition continue one another). */
  private readonly counters = new Map<string, (number | undefined)[]>();
  private readonly started = new Set<string>();

  constructor(pkg: DocxPackage, mainPart: string) {
    const partName = pkg.relationshipsOfType(mainPart, 'numbering')[0]?.partName;
    if (!partName || !pkg.has(partName)) return;
    const root = pkg.xml(partName);
    const styleLinkToAbs = new Map<string, string>();
    const numStyleLink = new Map<string, string>();
    for (const node of root.children) {
      if (!is(node, W, 'abstractNum')) continue;
      const aid = attribute(node, W, 'abstractNumId') ?? '';
      const sl = value(node, 'styleLink');
      if (sl) styleLinkToAbs.set(sl, aid);
      const nsl = value(node, 'numStyleLink');
      if (nsl) numStyleLink.set(aid, nsl);
      const levels = new Map<number, Level>();
      for (const lvl of node.children) if (is(lvl, W, 'lvl')) levels.set(Number(attribute(lvl, W, 'ilvl') ?? 0), readLevel(lvl));
      this.definitions.set(aid, levels);
    }

    const styleToNum = new Map<string, string>();
    const stylesPart = pkg.relationshipsOfType(mainPart, 'styles')[0]?.partName;
    if (stylesPart && pkg.has(stylesPart)) {
      const sRoot = pkg.xml(stylesPart);
      for (const st of sRoot.children) {
        if (!is(st, W, 'style') || attribute(st, W, 'type') !== 'numbering') continue;
        const sid = attribute(st, W, 'styleId') ?? '';
        const pPr = child(st, W, 'pPr');
        const numId = value(pPr && child(pPr, W, 'numPr'), 'numId');
        if (sid && numId) styleToNum.set(sid, numId);
      }
    }
    const numToAbs = new Map<string, string>();
    for (const node of root.children) {
      if (!is(node, W, 'num')) continue;
      const nid = attribute(node, W, 'numId') ?? '';
      const aid = value(node, 'abstractNumId') ?? '';
      if (nid && aid) numToAbs.set(nid, aid);
    }

    const resolveDefinition = (start: string): string => {
      let cur = start;
      for (let step = 0; step < 8; step++) {
        const linkedStyle = numStyleLink.get(cur);
        if (!linkedStyle) break;
        const direct = styleLinkToAbs.get(linkedStyle);
        if (direct && direct !== cur) {
          cur = direct;
          continue;
        }
        const viaNum = styleToNum.get(linkedStyle);
        const viaAbs = viaNum ? numToAbs.get(viaNum) : undefined;
        if (viaAbs && viaAbs !== cur) {
          cur = viaAbs;
          continue;
        }
        break;
      }
      return cur;
    };

    for (const node of root.children) {
      if (!is(node, W, 'num')) continue;
      const rawDefinition = value(node, 'abstractNumId') ?? '';
      const definition = resolveDefinition(rawDefinition);
      const levels = new Map(this.definitions.get(definition) ?? []);
      const restarts = new Map<number, number>();
      for (const override of node.children) {
        if (!is(override, W, 'lvlOverride')) continue;
        const ilvl = Number(attribute(override, W, 'ilvl') ?? 0);
        const lvl = child(override, W, 'lvl');
        if (lvl) levels.set(ilvl, readLevel(lvl, levels.get(ilvl)));
        const startOverride = value(override, 'startOverride');
        if (startOverride !== undefined) restarts.set(ilvl, Number(startOverride));
      }
      this.lists.set(attribute(node, W, 'numId') ?? '', { definition, levels, restarts });
    }
  }

  /** The bullet a list item is printed with ('' when the paragraph is not a bulleted item). Does not advance any counter. */
  bulletOf(numPr: XmlElement | undefined): string {
    const numId = value(numPr, 'numId');
    if (numId === undefined || numId === '0') return '';
    const level = this.lists.get(numId)?.levels.get(Number(value(numPr, 'ilvl') ?? 0));
    return level?.format === 'bullet' ? level.text : '';
  }

  /**
   * A reading that must not count: `read` is run and the counters are then put back as they were. (The two stored
   * forms of a text box are each read to compare them; only the one that is shown takes numbers. Found on a real
   * contract: a numbered list running through a text box and on into the main text.)
   */
  withoutCounting<T>(read: () => T): T {
    const counters = new Map([...this.counters].map(([key, values]) => [key, [...values]] as [string, (number | undefined)[]]));
    const started = new Set(this.started);
    try {
      return read();
    } finally {
      this.counters.clear();
      for (const [key, values] of counters) this.counters.set(key, values);
      this.started.clear();
      for (const id of started) this.started.add(id);
    }
  }

  /**
   * The label of the next paragraph carrying this numbering, advancing the
   * counters. '' when the paragraph is not numbered or its label cannot be
   * worked out (bullets, unsupported formats).
   */
  next(numPr: XmlElement | undefined): string {
    const numId = value(numPr, 'numId');
    if (numId === undefined || numId === '0') return '';
    const list = this.lists.get(numId);
    if (!list) return '';
    const ilvl = Number(value(numPr, 'ilvl') ?? 0);
    let counters = this.counters.get(list.definition);
    if (!counters) this.counters.set(list.definition, (counters = []));

    const level = list.levels.get(ilvl);
    if (!level) return '';
    // Fill unset shallower levels without resetting any counter that is already set.
    for (let shallower = 0; shallower < ilvl; shallower++) {
      if (counters[shallower] === undefined) {
        counters[shallower] = list.restarts.get(shallower) ?? list.levels.get(shallower)?.start ?? 1;
        this.started.add(`${numId}:${shallower}`);
      }
    }
    const levelKey = `${numId}:${ilvl}`;
    if (!this.started.has(levelKey)) {
      this.started.add(levelKey);
      const overrideStart = list.restarts.get(ilvl);
      if (overrideStart !== undefined) {
        counters[ilvl] = overrideStart - 1;
        for (let deeper = ilvl + 1; deeper < counters.length; deeper++) counters[deeper] = undefined;
      }
    }
    counters[ilvl] = (counters[ilvl] ?? level.start - 1) + 1;
    // Deeper levels start again, unless a level says it restarts only after a particular shallower one.
    for (let deeper = ilvl + 1; deeper < counters.length; deeper++) {
      const restartAfter = list.levels.get(deeper)?.restartAfter;
      if (restartAfter === undefined || (restartAfter !== 0 && ilvl < restartAfter)) counters[deeper] = undefined;
    }

    if (level.format === 'bullet' || level.format === 'none') return '';
    let unsupported = false;
    const label = level.text.replace(/%(\d)/g, (_, digit: string) => {
      const index = Number(digit) - 1;
      const formatted = formatNumber(counters![index] ?? list.levels.get(index)?.start ?? 1, list.levels.get(index)?.format ?? 'decimal');
      if (formatted === undefined) unsupported = true;
      return formatted ?? '';
    });
    return unsupported ? '' : label;
  }
}
