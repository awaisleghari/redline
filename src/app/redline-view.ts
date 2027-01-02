/**
 * The redline as the page shows it: as the document really looks.
 *
 * The compare engine turns the static redline (a Word file the Checker has
 * passed) into a web page meant to be laid out as real pages: the document's
 * own fonts, sizes, colours and spacing, its tables, pictures, headers,
 * footers and footnotes. This module rebuilds that page inside ours, in a
 * part of the page that is sealed off from the rest (a shadow root): the
 * document's styles cannot reach the site, and the site's cannot reach the
 * document. It keeps the words, the structure and the look; it drops what a
 * document has no business bringing (scripts, links that lead somewhere,
 * outside resources); and it marks each change so the reader can step through
 * them and so the pages that hold one can be told from those that do not.
 * The engine's own page layout then flows the document onto pages.
 *
 * App code: neither Producer nor Checker. It never alters a word, and it shows
 * only a file it was handed.
 */
import { PaginationEngine } from 'docxodus/core';
import { fontsSettled, provideFonts } from './fonts';

export type MarkKind = 'ins' | 'del' | 'mvf' | 'mvt' | 'fmt';

/**
 * How the Producer formats each kind of change (src/producer/static-redline.ts).
 * Copied here, not imported, so the page does not have to load the Producer;
 * a unit test holds the two to each other.
 */
export const REDLINE_LOOK = {
  inserted: ['0000FF', 'AA00AA'],
  deleted: ['FF0000', 'C55A11'],
  moved: '008000',
  formatFill: 'FFF2CC',
} as const;

const ALLOWED_TAGS = new Set(['p', 'span', 'div', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'td', 'th', 'colgroup', 'col', 'caption', 'ul', 'ol', 'li', 'br', 'hr', 'sup', 'sub', 'a', 'b', 'strong', 'i', 'em', 'u', 's', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'img', 'header', 'footer', 'section', 'ins', 'del', 'blockquote', 'pre']);
/** Removed with everything inside them. Any other unknown element is unwrapped: its words are kept. */
const DROPPED_TAGS = new Set(['script', 'style', 'link', 'meta', 'title', 'head', 'iframe', 'frame', 'object', 'embed', 'form', 'input', 'button', 'select', 'textarea', 'audio', 'video', 'source', 'template', 'noscript', 'base']);
/** Attributes that say how something is laid out. Everything else goes, above all whatever could run or fetch: `on…`, `href`, `src` (but a picture stored in the document), `action`. */
const KEPT_ATTRIBUTES = new Set(['id', 'dir', 'lang', 'colspan', 'rowspan', 'span', 'value', 'start', 'type', 'alt', 'width', 'height']);
/** In a declaration: a fetch (`url(`), old script hooks, or something that could break out of a style block. */
const UNSAFE_VALUE = /url\(|expression\(|@import|javascript:|[<>{}]/i;
/** A piece of the document may not pin itself to the window or follow the scrolling. */
const UNSAFE_POSITION = /^(fixed|sticky)$/i;

interface Look {
  color?: string;
  line?: string;
  style?: string;
  fill?: string;
}

function hex(color: string): string | undefined {
  const rgb = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(color);
  if (rgb) return [rgb[1], rgb[2], rgb[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('').toUpperCase();
  const short = /^#([0-9a-f]{3})$/i.exec(color);
  if (short) return short[1]!.split('').map((c) => c + c).join('').toUpperCase();
  return /^#([0-9a-f]{6})$/i.exec(color)?.[1]?.toUpperCase();
}

function lookOf(style: CSSStyleDeclaration): Look {
  return {
    color: hex(style.getPropertyValue('color')),
    line: style.getPropertyValue('text-decoration-line') || undefined,
    style: style.getPropertyValue('text-decoration-style') || undefined,
    fill: hex(style.getPropertyValue('background-color')),
  };
}

/**
 * The declarations of a rule (or of an inline style) as CSS text, exactly as the engine wrote them unless
 * something in them is unsafe; then each declaration is looked at on its own and only the safe ones are kept.
 */
function safeDeclarations(style: CSSStyleDeclaration): string {
  const whole = style.cssText;
  if (!UNSAFE_VALUE.test(whole) && !/position\s*:\s*(fixed|sticky)/i.test(whole)) return whole;
  const out: string[] = [];
  for (let i = 0; i < style.length; i++) {
    const name = style.item(i);
    const value = style.getPropertyValue(name).trim();
    if (!value || UNSAFE_VALUE.test(value)) continue;
    if (name === 'position' && UNSAFE_POSITION.test(value)) continue;
    out.push(`${name}: ${value}${style.getPropertyPriority(name) ? ' !important' : ''}`);
  }
  return out.join('; ');
}

/**
 * Which change a piece of text is, from how it is formatted. The text may carry a line of its own as well
 * (a deleted underlined heading is underlined and struck), so the strike is looked for first.
 */
function kindOfLook(look: Look, inserted: string, deleted: string): MarkKind | undefined {
  const double = look.style === 'double';
  const lines = (look.line ?? '').split(/\s+/);
  const struck = lines.includes('line-through');
  const underlined = lines.includes('underline');
  if (struck && double && look.color === REDLINE_LOOK.moved) return 'mvf';
  if (struck && !double && look.color === deleted) return 'del';
  if (underlined && double && look.color === inserted) return 'ins';
  if (underlined && double && look.color === REDLINE_LOOK.moved) return 'mvt';
  if (look.fill === REDLINE_LOOK.formatFill) return 'fmt';
  return undefined;
}

function parse(html: string): Document {
  // Read as the engine's own page layout reads it (as HTML): the layout relies on what that reading adds, such as
  // the body of a table. Reading it runs nothing and fetches nothing.
  return new DOMParser().parseFromString(html, 'text/html');
}

/** A document's class names are kept, but none that this module gives out itself: a document cannot mark a change, or ring one. */
const classesOf = (element: Element): string[] => (element.getAttribute('class') ?? '').split(/\s+/).filter((token) => /^[A-Za-z0-9_-]+$/.test(token) && !/^(rl-|is-)/.test(token));
const isCover = (classes: string[]): boolean => classes.some((token) => token.startsWith('docx-RedlineCover'));

export interface RedlineModel {
  /** The document's own style rules, confined to the viewer's sealed root. */
  css: string;
  /** The document, cleaned and marked, not yet laid out as pages. Laying it out uses it up. */
  body: HTMLElement;
  /** How many changes can be stepped through. */
  stops: number;
  /** The font families the document asks for, as it names them. */
  fonts: string[];
  /** How much text the document holds, in characters. */
  characters: number;
}

/** The class of the element that stands for the document's `body` inside the sealed root. */
const ROOT_CLASS = 'rl-docroot';

/** One selector of the document's, confined to the document: `body` and `:root` become the root element; nothing may address the host. */
function confine(selector: string): string | undefined {
  const one = selector.trim();
  // Nor may it address the viewer's own pieces (the page labels, the ring round the current change, the marks), by class or by any other handle.
  if (!one || /:host|::part|::slotted|\bhtml\b|\.(rl|is)-|\[\s*(class|hidden|style|data-chg|data-legend)\b/i.test(one)) return undefined;
  return one.replace(/(^|[\s>+~,(])body(?![\w-])/g, `$1.${ROOT_CLASS}`).replace(/:root/g, `.${ROOT_CLASS}`);
}

/** The families a `font-family` value names, in order, without the generic ones. */
function familiesOf(value: string): string[] {
  const names: string[] = [];
  for (const part of value.match(/"[^"]*"|'[^']*'|[^,]+/g) ?? []) {
    const name = part.trim().replace(/^["']|["']$/g, '').trim();
    if (name && !/^(serif|sans-serif|monospace|cursive|fantasy|system-ui|inherit|initial|unset|revert|math|emoji|ui-[a-z-]+)$/i.test(name) && !/var\(/.test(name)) names.push(name);
  }
  return names;
}

/** Rebuild the engine's page as the viewer's document. */
export function buildRedline(html: string): RedlineModel {
  const source = parse(html);
  const fonts = new Set<string>();
  const noteFonts = (style: CSSStyleDeclaration): void => {
    const value = style.getPropertyValue('font-family');
    if (value) for (const name of familiesOf(value)) fonts.add(name);
  };

  // 1. The engine's style rules: what each class looks like, and the rules themselves, confined to the document.
  const looks = new Map<string, Look>();
  const rules: string[] = [];
  const sheet = new CSSStyleSheet();
  sheet.replaceSync(Array.from(source.querySelectorAll('style')).map((style) => style.textContent ?? '').join('\n'));
  for (const rule of Array.from(sheet.cssRules)) {
    // Only plain style rules: nothing that fetches (@import, @font-face) and nothing for print.
    if (!(rule instanceof CSSStyleRule)) continue;
    const single = /^[a-z0-9]*\.([A-Za-z0-9_-]+)$/.exec(rule.selectorText.trim());
    if (single) looks.set(single[1]!, lookOf(rule.style));
    noteFonts(rule.style);
    const selectors = rule.selectorText.split(',').map(confine).filter((one): one is string => !!one);
    const body = safeDeclarations(rule.style);
    if (selectors.length && body) rules.push(`${selectors.join(', ')} { ${body} }`);
  }

  // 2. Which colours this redline uses: the Producer switches to its second colour when the
  //    document's own text already looks like an insertion or a deletion. The cover page's legend shows which.
  const coverColors = new Set<string>();
  for (const span of Array.from(source.querySelectorAll('p span'))) {
    const paragraph = span.closest('p');
    if (!paragraph || !isCover(classesOf(paragraph))) continue;
    for (const token of classesOf(span)) {
      const color = looks.get(token)?.color;
      if (color) coverColors.add(color);
    }
  }
  const inserted = coverColors.has(REDLINE_LOOK.inserted[1]) && !coverColors.has(REDLINE_LOOK.inserted[0]) ? REDLINE_LOOK.inserted[1] : REDLINE_LOOK.inserted[0];
  const deleted = coverColors.has(REDLINE_LOOK.deleted[1]) && !coverColors.has(REDLINE_LOOK.deleted[0]) ? REDLINE_LOOK.deleted[1] : REDLINE_LOOK.deleted[0];
  const kindOfClass = new Map<string, MarkKind>();
  for (const [name, look] of looks) {
    const kind = kindOfLook(look, inserted, deleted);
    if (kind) kindOfClass.set(name, kind);
  }

  // 3. The document itself, element by element.
  const body = document.createElement('div');
  body.className = ROOT_CLASS;
  const scratch = document.createElement('span');
  const copy = (node: Node, into: Node, inCover: boolean, inherited: string | undefined): void => {
    if (node.nodeType === Node.TEXT_NODE) {
      if (node.nodeValue) into.appendChild(document.createTextNode(node.nodeValue));
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const from = node as Element;
    const tag = from.localName.toLowerCase();
    if (DROPPED_TAGS.has(tag)) return;
    if (!ALLOWED_TAGS.has(tag)) {
      for (const child of Array.from(from.childNodes)) copy(child, into, inCover, inherited);
      return;
    }
    const classes = classesOf(from);
    const to = document.createElement(tag);
    const mine: string[] = [];
    const cover = inCover || isCover(classes);
    if (cover && tag === 'p') mine.push('rl-cover');

    // Inline style: kept as the engine wrote it, unless unsafe. A change may also be marked inline.
    let look: Look = {};
    const inline = from.getAttribute('style');
    if (inline) {
      scratch.setAttribute('style', inline);
      look = lookOf(scratch.style);
      noteFonts(scratch.style);
      const kept = safeDeclarations(scratch.style);
      if (kept) to.setAttribute('style', kept);
      scratch.removeAttribute('style');
    }
    // The element's whole look: its classes' rules, then its own style; its colour may come from the span around it
    // (the engine wraps a moved-away underlined phrase as a green underlined span around a double-struck one).
    for (const token of classes) {
      const rule = looks.get(token);
      if (rule) look = { color: look.color ?? rule.color, line: look.line ?? rule.line, style: look.style ?? rule.style, fill: look.fill ?? rule.fill };
    }
    const color = look.color ?? inherited;
    let kind: MarkKind | undefined;
    for (const token of classes) kind ??= kindOfClass.get(token);
    kind ??= look.line || look.fill ? kindOfLook({ ...look, color }, inserted, deleted) : undefined;
    if (kind) {
      mine.push(`rl-${kind}`);
      if (cover) to.setAttribute('data-legend', '');
    }

    to.className = [...classes, ...mine].join(' ');
    if (!to.className) to.removeAttribute('class');
    for (const attribute of Array.from(from.attributes)) {
      const name = attribute.name.toLowerCase();
      // The engine's `data-…` notes drive its page layout; `data-chg` and `data-legend` are this module's own.
      if (KEPT_ATTRIBUTES.has(name) || (/^data-[a-z0-9-]+$/.test(name) && name !== 'data-chg' && name !== 'data-legend' && !UNSAFE_VALUE.test(attribute.value))) to.setAttribute(name, attribute.value);
    }
    if (tag === 'img') {
      const src = from.getAttribute('src') ?? '';
      // Pictures stored inside the document only; nothing is fetched from anywhere.
      if (!/^data:image\/(png|jpe?g|gif|webp|bmp);base64,/i.test(src)) return;
      to.setAttribute('src', src);
    }
    into.appendChild(to);
    for (const child of Array.from(from.childNodes)) copy(child, to, cover, color);
  };
  for (const attribute of Array.from(source.body.attributes)) if (/^data-[a-z0-9-]+$/.test(attribute.name) && !UNSAFE_VALUE.test(attribute.value)) body.setAttribute(attribute.name, attribute.value);
  for (const child of Array.from(source.body.childNodes)) copy(child, body, false, undefined);

  return { css: rules.join('\n'), body, stops: numberChanges(body), fonts: Array.from(fonts), characters: (body.textContent ?? '').length };
}

const BLOCKS = 'p, li, td, th, h1, h2, h3, h4, h5, h6, pre, blockquote';
const MARKS = '.rl-ins, .rl-del, .rl-mvf, .rl-mvt, .rl-fmt';
/** A piece of the document that stands apart from its running text: one header or footer, one footnote or endnote. */
const PARTS = '[data-hf-type], [data-footnote-id], header, footer, section';
const kindOf = (element: Element): MarkKind => (['ins', 'del', 'mvf', 'mvt', 'fmt'] as const).find((kind) => element.classList.contains(`rl-${kind}`))!;

/**
 * Number the changes, in reading order, the way the Producer counts them: a
 * change is an unbroken stretch of text of one kind. A stretch runs on into the
 * next paragraph only when the whole of the earlier paragraph belongs to it. A
 * move is one change with two ends. Each marked element gets `data-chg`.
 *
 * The engine lists a header or a footer once for every section that shows it.
 * A change in it is still one change: a repeat takes the numbers of the first.
 */
function numberChanges(master: HTMLElement): number {
  interface Group { kind: MarkKind; elements: Element[]; text: string }
  const groups: Group[] = [];
  let current: Group | undefined;
  let lastBlock: Element | null = null;
  let lastPart: Element | null = null;
  let blockAllOneKind = false;

  // Repeats of a header or footer: the same words, marks and structure as one seen before.
  const firstOf = new Map<string, Element>();
  const repeats = new Map<Element, Element>();
  for (const entry of Array.from(master.querySelectorAll('[data-hf-type]'))) {
    if (!entry.querySelector(MARKS)) continue;
    const key = entry.innerHTML;
    const first = firstOf.get(key);
    if (first) repeats.set(entry, first);
    else firstOf.set(key, entry);
  }

  const walker = document.createTreeWalker(master, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const parent = node.parentElement!;
    if (!node.nodeValue || parent.closest('[data-list-marker], [data-legend]')) continue;
    const mark = parent.closest(MARKS);
    const block = parent.closest(BLOCKS);
    const part = parent.closest(PARTS);
    if (parent.closest('.rl-cover')) continue;
    if (part && repeats.has(part)) continue;
    const kind = mark ? kindOf(mark) : undefined;
    const newBlock = block !== lastBlock;
    if (newBlock) {
      // Crossing a paragraph mark: the stretch survives only if the paragraph just left was all of this kind.
      if (!(current && blockAllOneKind && kind === current.kind && kind !== 'fmt' && part === lastPart)) current = undefined;
      blockAllOneKind = true;
      lastBlock = block;
      lastPart = part;
    }
    if (!kind) {
      current = undefined;
      blockAllOneKind = false;
      continue;
    }
    if (!current || current.kind !== kind) {
      if (current) blockAllOneKind = false;
      current = { kind, elements: [], text: '' };
      groups.push(current);
    }
    if (current.elements[current.elements.length - 1] !== mark) current.elements.push(mark!);
    // The old clause number the Producer types in front of a removed or moved-away clause is part of the mark, not of the clause's words.
    if (!parent.closest('[class*="docx-RedlineOldNumber"]')) current.text += node.nodeValue;
  }

  // A move is one change: pair each "moved from" with the "moved to" that holds the same words.
  const squash = (text: string): string => text.replace(/\s+/g, ' ').trim();
  const destinations = groups.filter((group) => group.kind === 'mvt');
  const partner = new Map<Group, Group>();
  const taken = new Set<Group>();
  for (const origin of groups) {
    if (origin.kind !== 'mvf') continue;
    const match = destinations.find((candidate) => !taken.has(candidate) && squash(candidate.text) === squash(origin.text));
    if (match) {
      taken.add(match);
      partner.set(origin, match);
      partner.set(match, origin);
    }
  }
  let count = 0;
  const numbered = new Map<Group, number>();
  for (const group of groups) {
    const other = partner.get(group);
    const number = (other && numbered.get(other)) || ++count;
    numbered.set(group, number);
    for (const element of group.elements) element.setAttribute('data-chg', String(number));
  }
  // A repeat has the same elements in the same order as the first, so the numbers carry over one for one.
  for (const [repeat, first] of repeats) {
    const from = Array.from(first.querySelectorAll('*'));
    Array.from(repeat.querySelectorAll('*')).forEach((element, index) => {
      const number = from[index]?.getAttribute('data-chg');
      if (number) element.setAttribute('data-chg', number);
    });
  }
  return count;
}

/** The viewer's own few rules inside the sealed root. They come after the document's, and win where both speak. */
const VIEW_CSS = `
:host { all: initial; visibility: inherit; display: block; contain: layout style; }
.${ROOT_CLASS} { display: block; position: relative; overflow: visible; contain: layout style; }
.page-staging { position: absolute !important; left: -9999px !important; top: 0 !important; visibility: hidden !important; }
.page-container { display: flex !important; flex-direction: column !important; align-items: center !important; gap: 0 !important; padding: 0 !important; margin: 0 !important; background: transparent !important; min-height: 0 !important; }
.page-box { flex: none; zoom: var(--rl-zoom, 1); border-radius: 3px; box-shadow: none !important; }
.page-box[hidden], .rl-pagelabel[hidden] { display: none !important; }
.page-box a { pointer-events: none; cursor: text; }
.rl-pagelabel { margin: 10px 0 26px; font: 400 14px/1.5 'Mona Sans', Arial, sans-serif; color: var(--rl-soft, #8B9099); text-align: center; user-select: none; }
.rl-pagelabel:last-child { margin-bottom: 0; }
.rl-gap { box-sizing: border-box; width: min(100%, 520px); margin: 2px 0 28px; padding: 9px 16px; font: 400 15.5px/1.5 'Mona Sans', Arial, sans-serif; color: var(--rl-soft, #8B9099); text-align: center; user-select: none; }
.rl-here { border-radius: 2px; box-shadow: 0 0 0 6px rgb(23 24 29 / .1); background-color: rgb(23 24 29 / .1); }
:is(.rl-cur, .rl-dialog-highlight) { border-radius: 2px; background-color: rgb(23 24 29 / .07) !important; box-shadow: 0 0 0 2px rgb(23 24 29 / .72); }
:host(.rl-dark) .page-box { filter: invert(0.91) hue-rotate(180deg); }
:host(.rl-dark) .page-box img { filter: invert(1) hue-rotate(180deg); }
.page-header:has([data-docx-floating]), .page-footer:has([data-docx-floating]) { overflow: visible !important; }
`;

function formatEachPageNum(n: number, fmt: string): string {
  if (fmt === 'decimalZero') return n < 10 ? `0${n}` : String(n);
  if (fmt === 'lowerLetter' || fmt === 'upperLetter') {
    if (n < 1) return '';
    const ch = String.fromCharCode((fmt === 'upperLetter' ? 65 : 97) + ((n - 1) % 26));
    return ch.repeat(Math.floor((n - 1) / 26) + 1);
  }
  if (fmt === 'lowerRoman' || fmt === 'upperRoman') {
    if (n < 1 || n > 3999) return '';
    const table: [number, string][] = [
      [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
      [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
    ];
    let rem = n;
    let out = '';
    for (const [sz, sym] of table) {
      while (rem >= sz) {
        out += sym;
        rem -= sz;
      }
    }
    return fmt === 'upperRoman' ? out.toUpperCase() : out;
  }
  if (fmt === 'chicago') {
    const syms = ['*', '†', '‡', '§'];
    if (n < 1) return '';
    return syms[(n - 1) % 4]!.repeat(Math.floor((n - 1) / 4) + 1);
  }
  return String(n);
}

/**
 * Resolve tab spacer widths against actual rendered font metrics inside the browser
 * before PaginationEngine paginates. Ensures left tabs reach their stop and right/center/decimal
 * tabs share one crisp alignment edge even on bold, proportional, or wrapped TOC lines.
 */
function resolveTabsInContainer(container: HTMLElement, defaultTabPx: number, scale: number): void {
  const safeScale = Number.isFinite(scale) && scale > 0.05 ? scale : 1;
  const pxPerPt = 96 / 72;
  const range = document.createRange();
  const findRangeEndAfterTab = (p: HTMLElement, wrapEl: HTMLElement): { node: Node; offset: number } | undefined => {
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_ELEMENT);
    walker.currentNode = wrapEl;
    for (let el = walker.nextNode() as Element | null; el; el = walker.nextNode() as Element | null) {
      if (el.hasAttribute('data-docx-tab-wrap') || el.hasAttribute('data-docx-tab') || el.localName === 'br') {
        if (wrapEl.contains(el)) continue;
        return { node: el.parentNode!, offset: Array.from(el.parentNode!.childNodes).indexOf(el) };
      }
    }
    return undefined;
  };
  const measureRangeTextWidth = (p: HTMLElement, r: Range): number => {
    let total = 0;
    const tw = document.createTreeWalker(p, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
    const sub = document.createRange();
    for (let node = tw.nextNode(); node; node = tw.nextNode()) {
      if (!r.intersectsNode(node)) continue;
      if (node.nodeType === Node.TEXT_NODE) {
        const val = node.nodeValue ?? '';
        if (!val) continue;
        const startOff = node === r.startContainer ? r.startOffset : 0;
        const endOff = node === r.endContainer ? r.endOffset : val.length;
        if (endOff <= startOff) continue;
        sub.setStart(node, startOff);
        sub.setEnd(node, endOff);
        for (const rect of Array.from(sub.getClientRects())) {
          if (rect.width > 0.05) total += rect.width;
        }
      } else if (node.nodeType === Node.ELEMENT_NODE) {
        const el = node as Element;
        if (el.localName === 'img' || (el.matches('[data-docx-symbol="true"], [data-docx-symbol-text]') && !el.textContent?.trim())) {
          const rect = el.getBoundingClientRect();
          if (rect.width > 0.05) total += rect.width;
        }
      }
    }
    return total;
  };
  interface TabStop {
    posPx: number;
    align: string;
    leader: string;
  }
  const parseStops = (raw: string | undefined): TabStop[] => {
    if (!raw) return [];
    const stops: TabStop[] = [];
    for (const part of raw.split(',')) {
      if (!part) continue;
      const [posStr, align = 'left', leader = ''] = part.split(':');
      const posPt = Number(posStr);
      if (!Number.isFinite(posPt)) continue;
      stops.push({ posPx: posPt * pxPerPt, align, leader });
    }
    stops.sort((a, b) => a.posPx - b.posPx);
    return stops;
  };
  const leaderBorder = (leader: string): string => {
    if (leader === 'dot') return '1px dotted currentColor';
    if (leader === 'hyphen' || leader === 'middleDot') return '1px dashed currentColor';
    if (leader === 'underscore' || leader === 'heavy') return '1px solid currentColor';
    return '';
  };

  for (const p of Array.from(container.querySelectorAll<HTMLElement>('p'))) {
    const tabEls = Array.from(p.querySelectorAll<HTMLElement>('[data-docx-tab]'));
    if (tabEls.length === 0) continue;
    if (p.dataset.docxOrigMr !== undefined) {
      p.style.marginRight = p.dataset.docxOrigMr;
    }
    const cs = getComputedStyle(p);
    const marginLeftPx = parseFloat(cs.marginLeft) || 0;
    const marginRightPx = parseFloat(cs.marginRight) || 0;
    const pRect = p.getBoundingClientRect();
    if (pRect.width <= 1) continue;
    const originLeftZoomed = pRect.left - marginLeftPx * safeScale;
    const colRightPx = (pRect.right - originLeftZoomed) / safeScale;
    const fullRightPx = colRightPx + marginRightPx;
    const fontPx = parseFloat(cs.fontSize) || 13.3;
    const minGapPx = Math.max(2, fontPx * 0.2);
    const stops = parseStops(p.dataset.docxTabs);
    const hasHanging = p.dataset.docxHanging === '1';
    let lineOneY: number | undefined;

    for (const tabEl of tabEls) {
      if (tabEl.closest('p') !== p) continue;
      const wrapEl = tabEl.parentElement?.hasAttribute('data-docx-tab-wrap') ? tabEl.parentElement : tabEl;
      wrapEl.style.width = '0px';
      const tabRect = wrapEl.getBoundingClientRect();
      if (lineOneY === undefined) lineOneY = tabRect.top;
      const curX = (tabRect.left - originLeftZoomed) / safeScale;
      const onFirstLine = Math.abs(tabRect.top - lineOneY) < fontPx * 0.6 * safeScale;
      const isPtab = tabEl.getAttribute('data-docx-ptab') === 'true';
      const isMarkerTab = tabEl.getAttribute('data-list-marker-tab') === 'true';

      let align = tabEl.getAttribute('data-docx-tab') || 'left';
      let leader = tabEl.getAttribute('data-docx-tab-leader') || '';
      const stopPosRaw = tabEl.getAttribute('data-docx-tab-pos');
      let stopX = stopPosRaw !== null && stopPosRaw !== '' ? Number(stopPosRaw) * pxPerPt : Number.NaN;

      if (!isPtab && !isMarkerTab && stops.length > 0) {
        const hangingStop = onFirstLine && hasHanging && curX < marginLeftPx - 0.5 ? marginLeftPx : undefined;
        const explicit = stops.find((s) => s.posPx > curX + 0.5);
        if (hangingStop !== undefined && (!explicit || hangingStop <= explicit.posPx + 0.5)) {
          align = 'left';
          stopX = hangingStop;
          leader = '';
        } else if (explicit) {
          align = explicit.align;
          stopX = explicit.posPx;
          leader = explicit.leader;
        } else {
          align = 'left';
          stopX = (Math.floor(curX / defaultTabPx + 1e-6) + 1) * defaultTabPx;
          leader = '';
        }
        tabEl.setAttribute('data-docx-tab', align);
        tabEl.setAttribute('data-docx-tab-pos', (stopX / pxPerPt).toFixed(2));
        if (leader && leader !== 'none') tabEl.setAttribute('data-docx-tab-leader', leader);
        else tabEl.removeAttribute('data-docx-tab-leader');
        tabEl.style.borderBottom = leaderBorder(leader) || tabEl.dataset.docxTabUnderlineStyle || '';
      }

      let gapPx: number;
      if (align === 'left') {
        const targetX = Number.isFinite(stopX) && stopX > curX + 0.5
          ? stopX
          : (Math.floor(curX / defaultTabPx + 1e-6) + 1) * defaultTabPx;
        gapPx = Math.max(minGapPx, targetX - curX);
      } else {
        range.setStartAfter(wrapEl);
        const stopEnd = findRangeEndAfterTab(p, wrapEl);
        if (stopEnd) range.setEnd(stopEnd.node, stopEnd.offset);
        else range.setEnd(p, p.childNodes.length);
        const afterWidthPx = measureRangeTextWidth(p, range) / safeScale;
        const limitRightPx =
          Number.isFinite(stopX) && stopX > colRightPx + 0.5 && stopX <= fullRightPx + 0.5
            ? Math.min(stopX, fullRightPx)
            : colRightPx;
        const effStopX = Number.isFinite(stopX) ? Math.min(stopX, limitRightPx) : colRightPx;
        if (!stopEnd && Number.isFinite(stopX) && stopX > colRightPx + 0.5 && stopX <= fullRightPx + 0.5) {
          if (p.dataset.docxOrigMr === undefined) p.dataset.docxOrigMr = p.style.marginRight;
          const extraRightPx = stopX - colRightPx;
          p.style.marginRight = `${Math.max(0, marginRightPx - extraRightPx).toFixed(2)}px`;
        }
        if (align === 'right' || align === 'end') {
          const rawGap = effStopX - curX - afterWidthPx - 1.0;
          if (rawGap >= minGapPx) {
            gapPx = rawGap;
          } else {
            gapPx = Math.max(minGapPx, effStopX - marginLeftPx - afterWidthPx - 1.0);
          }
        } else if (align === 'center') {
          gapPx = Math.max(minGapPx, Math.min(effStopX - curX - afterWidthPx / 2, limitRightPx - curX - afterWidthPx - 1.0));
        } else {
          const text = range.toString();
          const dotIdx = text.indexOf('.');
          let decPx = afterWidthPx;
          if (dotIdx >= 0) {
            const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
            let seen = 0;
            let dotFound = false;
            for (let tn = tw.nextNode(); tn; tn = tw.nextNode()) {
              if (!range.intersectsNode(tn)) continue;
              const val = tn.nodeValue ?? '';
              const startOff = tn === range.startContainer ? range.startOffset : 0;
              const endOff = tn === range.endContainer ? range.endOffset : val.length;
              const sliceLen = Math.max(0, endOff - startOff);
              if (seen + sliceLen > dotIdx) {
                const decRange = document.createRange();
                decRange.setStart(range.startContainer, range.startOffset);
                decRange.setEnd(tn, startOff + (dotIdx - seen));
                decPx = measureRangeTextWidth(p, decRange) / safeScale;
                dotFound = true;
                break;
              }
              seen += sliceLen;
            }
            if (!dotFound) decPx = afterWidthPx;
          }
          gapPx = Math.max(minGapPx, Math.min(effStopX - curX - decPx, limitRightPx - curX - afterWidthPx - 1.0));
        }
      }
      wrapEl.style.width = `${gapPx.toFixed(2)}px`;
      tabEl.setAttribute('data-docx-tab-width', (gapPx / 96).toFixed(3));
    }
  }
}

function resolveBrowserTabs(staging: HTMLElement): void {
  const defaultTabPt = Number(staging.dataset.docxDefaultTab) || 36;
  const defaultTabPx = defaultTabPt * (96 / 72);
  const sectionWidths = new Map<string, number>();
  const containers: Array<{ el: HTMLElement; widthPt: number }> = [];

  for (const sec of Array.from(staging.querySelectorAll<HTMLElement>(':scope > div[data-section-index]'))) {
    const cw = Number(sec.dataset.contentWidth);
    if (Number.isFinite(cw) && cw > 12) {
      sectionWidths.set(sec.dataset.sectionIndex ?? '', cw);
      containers.push({ el: sec, widthPt: cw });
    }
  }
  const hfRegistry = staging.querySelector<HTMLElement>('#pagination-hf-registry');
  const prevHfDisplay = hfRegistry?.style.display ?? '';
  if (hfRegistry) {
    hfRegistry.style.display = 'block';
    hfRegistry.style.visibility = 'hidden';
    for (const hf of Array.from(hfRegistry.querySelectorAll<HTMLElement>(':scope > [data-hf-type]'))) {
      const cw = sectionWidths.get(hf.dataset.section ?? '');
      if (cw) containers.push({ el: hf, widthPt: cw });
    }
  }

  const saved: Array<{ el: HTMLElement; width: string; boxSizing: string }> = [];
  for (const { el, widthPt } of containers) {
    saved.push({ el, width: el.style.width, boxSizing: el.style.boxSizing });
    el.style.width = `${widthPt}pt`;
    el.style.boxSizing = 'border-box';
  }

  for (const { el } of containers) {
    resolveTabsInContainer(el, defaultTabPx, 1);
  }

  for (const s of saved) {
    s.el.style.width = s.width;
    s.el.style.boxSizing = s.boxSizing;
  }
  if (hfRegistry) {
    hfRegistry.style.display = prevHfDisplay;
    hfRegistry.style.visibility = '';
  }
}

export interface PagesView {
  /** How many pages the document has. */
  pages: number;
  /**
   * The pages that hold a change, from 1, in order. The cover page (page 1) is not a change. A change in a header
   * or footer is printed on every page the header or footer runs on: it makes a changed page of the first page it
   * appears on, not of every page.
   */
  changed: number[];
  /** The pages whose only changes are a header's or footer's, already shown on an earlier page. */
  repeats: number[];
}

/** The parts of a page that run from page to page. */
const RUNNING = '.page-header, .page-footer, [data-docx-anchor-origin="header"], [data-docx-anchor-origin="footer"]';

/**
 * What a page's header and footer show as changed: for each that holds a mark, its wording (numbers apart, since a
 * page number differs on every page) and each of its marks with the words it marks. Two pages with the same
 * answer show the same header or footer change.
 */
function runningChanges(box: HTMLElement): string[] {
  return Array.from(box.querySelectorAll<HTMLElement>(RUNNING)).flatMap((part) => {
    const marks = Array.from(part.querySelectorAll<HTMLElement>(`:is(${MARKS}):not([data-legend])`));
    if (marks.length === 0) return [];
    const marked = marks.map((mark) => `${Array.from(mark.classList).filter((name) => name.startsWith('rl-')).sort().join('.')}:${mark.textContent ?? ''}`);
    const isFooter = part.classList.contains('page-footer') || part.getAttribute('data-docx-anchor-origin') === 'footer';
    return [`${isFooter ? 'footer' : 'header'}|${(part.textContent ?? '').replace(/\d+/g, '#')}|${marked.join('|')}`];
  });
}

const pageBoxes = (root: ParentNode): HTMLElement[] => Array.from(root.querySelectorAll<HTMLElement>('.page-container > .page-box'));

/**
 * The paper never cuts words off. The engine divides what is taller than a page (a long paragraph, a long table
 * row) between pages. The little it cannot divide (cells merged down a table, for one) it leaves on one page and
 * cuts off at the foot. Such a page is made as long as its words need, so that all of them can be read, and its
 * label says so. (Whatever is fixed to the foot of the page, the footer and the footnotes, moves down with the foot.)
 */
interface LengthenPlan {
  box: HTMLElement;
  content: HTMLElement;
  parts: Array<{ part: HTMLElement; top: number }>;
  contentHeight: number;
  boxHeight: number;
}

function measureLengthen(box: HTMLElement): LengthenPlan | undefined {
  const content = box.querySelector<HTMLElement>(':scope > .page-content');
  if (!content) return undefined;
  const extra = content.scrollHeight - content.clientHeight;
  if (extra <= 2) return undefined;
  const foot = content.offsetTop + content.offsetHeight;
  const parts: Array<{ part: HTMLElement; top: number }> = [];
  for (const part of Array.from(box.children) as HTMLElement[]) {
    if (part !== content && part.style.top && part.style.top !== 'auto' && part.offsetTop >= foot - 1) parts.push({ part, top: part.offsetTop + extra });
  }
  return {
    box,
    content,
    parts,
    contentHeight: content.getBoundingClientRect().height + extra,
    boxHeight: box.getBoundingClientRect().height + extra,
  };
}

function applyLengthen(plan: LengthenPlan): void {
  for (const { part, top } of plan.parts) part.style.top = `${top}px`;
  plan.content.style.height = `${plan.contentHeight}px`;
  plan.box.style.height = `${plan.boxHeight}px`;
}

/**
 * Lay the document out as pages inside `host`. The host must be part of the page and take up room
 * (the layout measures real text), though it need not be visible. A model can be laid out once.
 *
 * The pages are measured in the document's own fonts, so those are seen to first (fonts.ts).
 */
export async function layOut(host: HTMLElement, model: RedlineModel): Promise<PagesView> {
  const root = host.shadowRoot ?? host.attachShadow({ mode: 'open' });
  // Pages are measured at their real size.
  host.style.removeProperty('--rl-zoom');
  const documentRules = document.createElement('style');
  documentRules.textContent = model.css;
  const viewRules = document.createElement('style');
  viewRules.textContent = VIEW_CSS;
  root.replaceChildren(documentRules, viewRules, model.body);

  const staging = model.body.querySelector<HTMLElement>('#pagination-staging');
  const container = model.body.querySelector<HTMLElement>('#pagination-container');
  if (!staging || !container) throw new Error('the document was not prepared for pages');
  await provideFonts(model.fonts);
  await fontsSettled(() => void staging.offsetHeight);
  // The viewer may have been emptied, or given another document, while the fonts were on their way.
  if (!model.body.isConnected) throw new Error('the viewer was given another document');
  const fnRestartEachPage = new Map<string, { start: number; fmt: string }>();
  for (const sec of Array.from(staging.querySelectorAll<HTMLElement>(':scope > div[data-section-index][data-fn-restart="eachPage"]'))) {
    const idx = sec.dataset.sectionIndex ?? '';
    const start = Number(sec.dataset.fnStart) || 1;
    const fmt = sec.dataset.fnFmt || 'decimal';
    fnRestartEachPage.set(idx, { start, fmt });
  }
  const isRustRenderer = staging.dataset.docxRenderer === 'rust';
  container.dataset.docxRenderer = isRustRenderer ? 'rust' : 'docxodus';
  container.dataset.docxDefaultTab = staging.dataset.docxDefaultTab ?? '36';
  if (isRustRenderer) resolveBrowserTabs(staging);
  staging.querySelectorAll('tr').forEach((tr, i) => {
    tr.setAttribute('data-rl-row', String(i + 1));
    let col = 0;
    for (const cell of Array.from(tr.children)) {
      if (cell.localName === 'td' || cell.localName === 'th') {
        cell.setAttribute('data-rl-col', String(col));
        const cs = Number(cell.getAttribute('colspan')) || 1;
        col += Math.max(1, cs);
      }
    }
  });
  new PaginationEngine(staging, container, { showPageNumbers: false, fragmentParagraphs: true, alignBaselinesToWord: true, commentColumnPlacement: 'outside' }).paginate();
  // The pages now hold everything; what they were made from is no longer needed.
  staging.remove();

  const boxes = pageBoxes(root);
  if (isRustRenderer) {
    for (const box of boxes) {
      if (typeof box.getBoundingClientRect !== 'function') break;
      const boxRect = box.getBoundingClientRect();
      if (boxRect.height <= 1 || boxRect.width <= 1) continue;
      const scale = box.offsetWidth > 0 ? boxRect.width / box.offsetWidth : 1;
      for (const anc of Array.from(box.querySelectorAll<HTMLElement>(':scope > [data-docx-drawing-anchor="true"]'))) {
        const vRel = anc.dataset.docxAnchorVRelative;
        if (vRel !== 'paragraph' && vRel !== 'line') continue;
        const ancRect = anc.getBoundingClientRect();
        if (ancRect.bottom > boxRect.bottom + 2 && ancRect.height < boxRect.height) {
          const shiftPx = (ancRect.bottom - boxRect.bottom) / scale;
          const curTopPx = parseFloat(anc.style.top) || (ancRect.top - boxRect.top) / scale;
          anc.style.top = `${Math.max(0, curTopPx - shiftPx).toFixed(2)}px`;
        }
      }
    }
  }
  if (fnRestartEachPage.size > 0) {
    for (const box of boxes) {
      const cfg = fnRestartEachPage.get(box.dataset.sectionIndex ?? '');
      if (!cfg) continue;
      let num = cfg.start;
      const labelById = new Map<string, string>();
      for (const ref of Array.from(box.querySelectorAll<HTMLElement>('.footnote-ref[data-footnote-id]'))) {
        if (ref.dataset.customMark === 'true') continue;
        const id = ref.dataset.footnoteId!;
        let label = labelById.get(id);
        if (!label) {
          label = formatEachPageNum(num++, cfg.fmt);
          labelById.set(id, label);
        }
        const sup = ref.querySelector('sup');
        if (sup) sup.textContent = label;
      }
      for (const item of Array.from(box.querySelectorAll<HTMLElement>('.page-footnotes .footnote-item[data-footnote-id]'))) {
        if (item.dataset.customMark === 'true') continue;
        const id = item.dataset.footnoteId!;
        const label = labelById.get(id);
        if (!label) continue;
        item.dataset.displayNumber = label;
        const numSpan = item.querySelector('.footnote-number span') ?? item.querySelector('.footnote-number');
        if (numSpan) numSpan.textContent = label;
      }
    }
  }

  const changed: number[] = [];
  const repeats: number[] = [];
  const shown = new Set<string>();
  // Batch all DOM measurements before any DOM mutations to avoid per-page style recalculations and reflows.
  const plans = boxes.map((box, index) => {
    if (index > 0) {
      const inText = Array.from(box.querySelectorAll<HTMLElement>(`:is(${MARKS}):not([data-legend])`)).some((mark) => !mark.closest(RUNNING));
      const running = runningChanges(box);
      const fresh = running.some((one) => !shown.has(one));
      for (const one of running) shown.add(one);
      if (inText || fresh) changed.push(index + 1);
      else if (running.length > 0) repeats.push(index + 1);
    }
    return { box, index, lengthenPlan: measureLengthen(box) };
  });
  for (const { box, index, lengthenPlan } of plans) {
    box.dataset.page = String(index + 1);
    if (lengthenPlan) applyLengthen(lengthenPlan);
    const label = document.createElement('div');
    label.className = 'rl-pagelabel';
    label.textContent = `page ${index + 1} of ${boxes.length}${lengthenPlan ? ' · longer than the paper, so that nothing on it is cut off' : ''}`;
    box.after(label);
  }
  fit(host);
  return { pages: boxes.length, changed, repeats };
}

/** Empty the viewer. */
export function clear(host: HTMLElement): void {
  host.shadowRoot?.replaceChildren();
}

/** Where the changes and pages are to be looked for: the sealed root, once there is one. */
export const contentOf = (host: HTMLElement): ParentNode => host.shadowRoot ?? host;

/**
 * How wide a page is before it is zoomed. Browsers disagree on whether `offsetWidth` already leaves the zoom out:
 * the ones that have `currentCSSZoom` do. Dividing by the zoom a second time made pages narrower than the room for them.
 */
export const naturalWidth = (box: HTMLElement, zoom: number): number => ('currentCSSZoom' in box ? box.offsetWidth : (box as HTMLElement).offsetWidth / zoom);

/** Pages are shown at their real size, scaled by user zoom and shrunk where the viewer is narrower than a page. */
export function fit(host: HTMLElement, userZoom = 1): void {
  const root = contentOf(host);
  const boxes = pageBoxes(root);
  if (!boxes.length || !host.clientWidth) return;
  const now = Number(host.style.getPropertyValue('--rl-zoom')) || 1;
  const widest = Math.max(...boxes.map((box) => naturalWidth(box, now)));
  const base = Math.min(1, host.clientWidth / widest);
  const zoom = Math.max(0.4, Math.min(2.5, base * userZoom));
  host.style.setProperty('--rl-zoom', zoom.toFixed(4));
  const container = root.querySelector<HTMLElement>('#pagination-container');
  if (container?.dataset.docxRenderer === 'rust') {
    const defaultTabPt = Number(container.dataset.docxDefaultTab) || 36;
    const defaultTabPx = defaultTabPt * (96 / 72);
    for (const box of boxes) {
      if (box.hidden) continue;
      const natW = naturalWidth(box, zoom);
      const rectW = box.getBoundingClientRect().width;
      if (rectW <= 1) continue;
      const scale = natW > 0 ? rectW / natW : zoom;
      resolveTabsInContainer(box, defaultTabPx, scale);
    }
  }
}

/** "pages 4 to 7" as a reader would say it. */
function span(from: number, to: number): string {
  return from === to ? `Page ${from} has` : to === from + 1 ? `Pages ${from} and ${to} have` : `Pages ${from} to ${to} have`;
}

/**
 * Show every page, or only the cover page and the pages that hold a change. Where pages are left out,
 * a line in their place says which.
 */
export function showPages(host: HTMLElement, view: PagesView, which: 'all' | 'changed'): void {
  const root = contentOf(host);
  for (const gap of Array.from(root.querySelectorAll('.rl-gap'))) gap.remove();
  const keep = new Set<number>([1, ...view.changed]);
  let run: { from: number; to: number; before: Element } | undefined;
  const close = (): void => {
    if (!run) return;
    const gap = document.createElement('div');
    gap.className = 'rl-gap';
    // (A change that shows nothing on the page, a picture or a page break added with no words changed, marks no page.)
    const repeated = view.repeats.some((page) => page >= run!.from && page <= run!.to);
    gap.textContent = `${span(run.from, run.to)} no marked changes${repeated ? ' other than a header or footer change shown on an earlier page' : ''}`;
    run.before.before(gap);
    run = undefined;
  };
  pageBoxes(root).forEach((box, index) => {
    const number = index + 1;
    const hide = which === 'changed' && !keep.has(number);
    box.hidden = hide;
    const label = box.nextElementSibling as HTMLElement | null;
    if (label?.classList.contains('rl-pagelabel')) label.hidden = hide;
    if (hide) run = run ? { ...run, to: number } : { from: number, to: number, before: box };
    else close();
  });
  close();
}

/** Compute the vertical Y position (or Infinity if no visible element exists) for every stop 1..total in one scan. */
export function measureStopPositions(elements: Iterable<HTMLElement>, total: number, origin: number): number[] {
  const firsts = Array.from({ length: total }, (): HTMLElement | undefined => undefined);
  for (const el of elements) {
    const chg = Number(el.dataset.chg);
    if (chg >= 1 && chg <= total && !firsts[chg - 1] && !el.closest('[hidden]')) firsts[chg - 1] = el;
  }
  return firsts.map((first) => (first ? first.getBoundingClientRect().top - origin : Number.POSITIVE_INFINITY));
}

export interface ViewerBlockSnap {
  kind: 'body' | 'textbox' | 'footnote' | 'endnote' | 'header' | 'footer';
  text: string;
  listMarker?: string;
  symbolCount?: number;
  symbols?: string[];
  noteNumber?: string;
  noteId?: string;
  customMark?: boolean;
  sourceAnchor?: string;
  fragmentIndex?: number;
  boxId?: string;
}

export interface ViewerOffPageText {
  text: string;
  side: 'top' | 'bottom' | 'left' | 'right';
}

export interface ViewerPageSnap {
  page: number;
  blocks: ViewerBlockSnap[];
  sectionIndex?: number;
  pageInSection?: number;
  displayedPageNumber?: string;
  isSectionFiller?: boolean;
  underlinedTabs?: number;
  offPageTexts?: ViewerOffPageText[];
}

const SKIP_INLINE_SELECTOR =
  '.footnote-ref, .endnote-ref, .footnote-number, .endnote-number, [data-field="PAGE"], [data-field="NUMPAGES"], [data-field="SECTIONPAGES"], [data-legacy-page-number="true"], [data-list-marker], [data-footnote-separator], [data-docx-repeated-header-row="true"]';

const BLOCK_SEP_TAGS = new Set(['p', 'div', 'tr', 'td', 'th', 'li', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6']);

function cleanBlockText(el: Element): string {
  const out: string[] = [];
  const walk = (node: Node): void => {
    if (node.nodeType === Node.TEXT_NODE) {
      if (node.nodeValue) out.push(node.nodeValue);
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const child = node as Element;
    if (child.matches(SKIP_INLINE_SELECTOR)) return;
    if (child.hasAttribute('data-docx-tab')) {
      out.push(' ');
      return;
    }
    if (child.localName === 'br') {
      out.push(' ');
      return;
    }
    const isBlock = child !== el && (BLOCK_SEP_TAGS.has(child.localName) || child.hasAttribute('data-docx-textbox-paragraph'));
    if (isBlock) out.push(' ');
    for (let c = child.firstChild; c; c = c.nextSibling) walk(c);
    if (isBlock) out.push(' ');
  };
  walk(el);
  return out.join('');
}

function extractSymbols(el: Element, skipNestedTextboxes = false): string[] {
  const out: string[] = [];
  const walk = (node: Node): void => {
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const child = node as Element;
    if (child.matches(SKIP_INLINE_SELECTOR)) return;
    if (skipNestedTextboxes && child.matches('[data-docx-textbox]')) return;
    if (child.matches('[data-docx-symbol="true"], [data-docx-symbol-text]')) {
      const sym = (child.getAttribute('data-docx-symbol-text') ?? child.textContent ?? '').trim();
      out.push(sym);
      return;
    }
    for (let c = child.firstChild; c; c = c.nextSibling) walk(c);
  };
  walk(el);
  return out;
}

function listMarkerText(p: Element): string | undefined {
  const marker = p.querySelector(':scope > [data-list-marker]');
  if (!marker) return undefined;
  const text = (marker.textContent ?? '').replace(/\s+/g, '').trim();
  return text || undefined;
}

function attachFragmentMeta(snap: ViewerBlockSnap, el: Element): void {
  const anchor = el.getAttribute('data-source-anchor-id');
  if (anchor) snap.sourceAnchor = anchor;
  const fragRaw = el.getAttribute('data-fragment-index');
  if (fragRaw !== null && fragRaw !== '') {
    const fragNum = Number(fragRaw);
    if (Number.isFinite(fragNum)) snap.fragmentIndex = fragNum;
  }
}

function collectTextboxParas(tb: Element): Element[] {
  const all = Array.from(tb.querySelectorAll('[data-docx-textbox-paragraph="true"], p, li, td, th'));
  return all.filter((el) => {
    let p = el.parentElement;
    while (p && p !== tb) {
      if (p.matches('[data-docx-textbox-paragraph="true"], p, li, td, th')) return false;
      p = p.parentElement;
    }
    return true;
  });
}

function hasExplicitHiddenVisibility(el: Element, stopAt: Element): boolean {
  let cur: Element | null = el;
  while (cur && cur !== stopAt) {
    const inlineVis = (cur as HTMLElement).style?.visibility;
    if (inlineVis === 'hidden' || inlineVis === 'collapse') return true;
    cur = cur.parentElement;
  }
  return false;
}

function isWordPositionedOffPage(
  anc: HTMLElement,
  side: ViewerOffPageText['side'],
  box: HTMLElement,
  pageRect: DOMRect,
): boolean {
  const pxToPt = 72 / 96;
  const pageW = (box.offsetWidth || pageRect.width) * pxToPt;
  const pageH = (box.offsetHeight || pageRect.height) * pxToPt;
  if (!(pageW > 0) || !(pageH > 0)) return false;

  const content = box.querySelector<HTMLElement>(':scope > .page-content');
  const marginLeft = content?.style?.left ? parseFloat(content.style.left) * pxToPt || 72 : 72;
  const marginTop = content?.style?.top ? parseFloat(content.style.top) * pxToPt || 72 : 72;
  const contentW = content?.style?.width ? parseFloat(content.style.width) * pxToPt : NaN;
  const contentH = content?.style?.height ? parseFloat(content.style.height) * pxToPt : NaN;
  const marginRight = Number.isFinite(contentW) ? Math.max(0, pageW - marginLeft - contentW) : 72;
  const marginBottom = Number.isFinite(contentH) ? Math.max(0, pageH - marginTop - contentH) : 72;

  if (side === 'left' || side === 'right') {
    const hRel = anc.dataset.docxAnchorHRelative;
    const hOff = Number(anc.dataset.docxAnchorHOffset);
    if (!Number.isFinite(hOff) || !hRel) return false;
    let wordLeftPt: number;
    if (hRel === 'page' || hRel === 'leftMargin') wordLeftPt = hOff;
    else if (hRel === 'rightMargin') wordLeftPt = pageW - marginRight + hOff;
    else if (hRel === 'margin' || hRel === 'column') wordLeftPt = marginLeft + hOff;
    else return false;
    const extW = Number(anc.dataset.docxAnchorExtentWidth);
    const wordRightPt = Number.isFinite(extW) && extW > 0 ? wordLeftPt + extW : wordLeftPt;
    return (side === 'left' && wordLeftPt < -1) || (side === 'right' && wordRightPt > pageW + 1);
  }

  const vRel = anc.dataset.docxAnchorVRelative;
  const vOff = Number(anc.dataset.docxAnchorVOffset);
  if (!Number.isFinite(vOff) || !vRel) return false;
  let wordTopPt: number;
  if (vRel === 'page' || vRel === 'topMargin') wordTopPt = vOff;
  else if (vRel === 'bottomMargin') wordTopPt = pageH - marginBottom + vOff;
  else if (vRel === 'margin') wordTopPt = marginTop + vOff;
  else return false;
  const extH = Number(anc.dataset.docxAnchorExtentHeight);
  const wordBottomPt = Number.isFinite(extH) && extH > 0 ? wordTopPt + extH : wordTopPt;
  return (side === 'top' && wordTopPt < -1) || (side === 'bottom' && wordBottomPt > pageH + 1);
}

function measureOffPageTexts(box: HTMLElement): ViewerOffPageText[] {
  if (typeof box.getBoundingClientRect !== 'function' || typeof document === 'undefined') return [];
  const pageRect = box.getBoundingClientRect();
  if (pageRect.width < 10 || pageRect.height < 10) return [];
  const tol = 4;
  const out: ViewerOffPageText[] = [];
  const boxHidden = typeof getComputedStyle === 'function' && getComputedStyle(box).visibility === 'hidden';
  const containers = Array.from(
    box.querySelectorAll<HTMLElement>(
      ':scope > .page-header, :scope > .page-footer, :scope > .page-content, :scope > .page-footnotes, :scope > [data-docx-drawing-anchor="true"]',
    ),
  );
  const range = document.createRange();
  for (const container of containers) {
    if (out.length >= 5) break;
    const cRect = container.getBoundingClientRect();
    if (cRect.width === 0 && cRect.height === 0) continue;
    if (
      cRect.left >= pageRect.left - tol &&
      cRect.right <= pageRect.right + tol &&
      cRect.top >= pageRect.top - tol &&
      cRect.bottom <= pageRect.bottom + tol
    ) {
      continue;
    }
    const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node && out.length < 5; node = walker.nextNode()) {
      const txt = node.nodeValue?.trim() ?? '';
      if (!txt) continue;
      const parent = node.parentElement;
      if (!parent) continue;
      if (parent.closest('[data-docx-repeated-header-row="true"], [data-footnote-separator], [hidden]')) continue;
      const pRect = parent.getBoundingClientRect();
      if (pRect.width === 0 && pRect.height === 0) continue;
      if (
        pRect.left >= pageRect.left - tol &&
        pRect.right <= pageRect.right + tol &&
        pRect.top >= pageRect.top - tol &&
        pRect.bottom <= pageRect.bottom + tol
      ) {
        continue;
      }
      const cs = getComputedStyle(parent);
      if (cs.display === 'none' || cs.opacity === '0') continue;
      if (boxHidden ? hasExplicitHiddenVisibility(parent, box) : cs.visibility === 'hidden') continue;
      range.selectNodeContents(node);
      const inFixedTable = !!parent.closest('table[data-docx-fixed-width="true"]');
      const anc = parent.closest<HTMLElement>('[data-docx-drawing-anchor="true"]');
      for (const r of Array.from(range.getClientRects())) {
        if (r.width <= 0.5 || r.height <= 0.5) continue;
        let side: ViewerOffPageText['side'] | undefined;
        if (r.bottom > pageRect.bottom + tol) side = 'bottom';
        else if (r.top < pageRect.top - tol) side = 'top';
        else if (r.left < pageRect.left - tol) side = 'left';
        else if (!inFixedTable && r.right > pageRect.right + tol) side = 'right';
        if (side) {
          if (anc && isWordPositionedOffPage(anc, side, box, pageRect)) break;
          out.push({ text: txt.slice(0, 40), side });
          break;
        }
      }
    }
  }
  return out;
}

/**
 * Extract an ordered text & automatic clause-number snapshot from laid-out `.page-box` elements
 * for the independent Checker (`src/checker/viewer-check.ts`).
 */
export function extractViewerSnapshot(root: ParentNode): ViewerPageSnap[] {
  const boxes = Array.from(root.querySelectorAll<HTMLElement>('.page-container > .page-box'));
  interface OpenRow {
    id: string;
    targetBlocks: ViewerBlockSnap[];
    cells: Map<number, ViewerBlockSnap[]>;
    childScopes: Set<string>;
  }
  const openRowByScope = new Map<string, OpenRow>();
  let nextBoxSeq = 1;
  const flushScope = (scope: string | null): void => {
    if (!scope) return;
    const row = openRowByScope.get(scope);
    if (!row) return;
    openRowByScope.delete(scope);
    const cols = [...row.cells.keys()].sort((a, b) => a - b);
    for (const col of cols) {
      const childScope = `${row.id}:${col}`;
      if (row.childScopes.has(childScope)) {
        flushScope(childScope);
        row.childScopes.delete(childScope);
      }
      for (const blk of row.cells.get(col)!) row.targetBlocks.push(blk);
    }
    for (const childScope of row.childScopes) {
      flushScope(childScope);
    }
    row.childScopes.clear();
  };

  const pages = boxes.map((box, index) => {
    const blocks: ViewerBlockSnap[] = [];
    const page = Number(box.dataset.page ?? box.dataset.pageNumber ?? index + 1) || index + 1;
    const sectionIndexRaw = box.dataset.sectionIndex;
    const pageInSectionRaw = box.dataset.pageInSection;
    const displayedPageNumber = box.dataset.displayedPageNumber || undefined;
    const isSectionFiller = box.dataset.sectionFiller === 'true' ? true : undefined;

    const pushEl = (
      el: Element,
      kind: ViewerBlockSnap['kind'],
      target: ViewerBlockSnap[],
      noteNumber?: string,
      customMark?: boolean,
      noteId?: string,
      boxId?: string,
    ): void => {
      if (el.closest('[data-docx-repeated-header-row="true"], [data-footnote-separator]')) return;
      const listMarker = kind === 'body' ? listMarkerText(el) : undefined;
      const text = cleanBlockText(el);
      const symbols = extractSymbols(el);
      if (text.trim() || listMarker || symbols.length > 0 || noteNumber || customMark) {
        const snap: ViewerBlockSnap = { kind, text };
        if (listMarker) snap.listMarker = listMarker;
        if (symbols.length > 0) {
          snap.symbolCount = symbols.length;
          snap.symbols = symbols;
        }
        if (noteNumber) snap.noteNumber = noteNumber;
        if (noteId) snap.noteId = noteId;
        if (customMark) snap.customMark = true;
        if (boxId) snap.boxId = boxId;
        attachFragmentMeta(snap, el);
        target.push(snap);
      }
    };

    const pushTextbox = (tb: Element, target: ViewerBlockSnap[]): void => {
      const boxId = `tb:${nextBoxSeq++}`;
      for (const p of collectTextboxParas(tb)) pushEl(p, 'textbox', target, undefined, undefined, undefined, boxId);
    };

    for (const header of Array.from(box.querySelectorAll(':scope > .page-header, :scope > [data-docx-anchor-origin="header"]'))) {
      const text = cleanBlockText(header);
      if (text.trim()) blocks.push({ kind: 'header', text });
    }

    const content = box.querySelector(':scope > .page-content');
    if (content) {
      const walkContent = (parent: Element, target: ViewerBlockSnap[], scope: string | null): void => {
        for (let c = parent.firstElementChild; c; c = c.nextElementSibling) {
          if (c.matches('[data-docx-repeated-header-row="true"], [data-footnote-separator], .page-break, [data-page-break="true"]')) continue;
          if (c.matches('[data-docx-math="true"]')) {
            flushScope(scope);
            pushEl(c, 'body', target);
            continue;
          }
          if (c.matches('[data-docx-textbox]')) {
            flushScope(scope);
            pushTextbox(c, target);
            continue;
          }
          if (c.matches('section.endnotes, [data-pagination-safe-endnote="true"]')) {
            flushScope(scope);
            if (c.localName === 'p') {
              const isCustom = c.getAttribute('data-custom-mark') === 'true';
              const enEl = c.querySelector('.endnote-number');
              const num = (enEl?.textContent ?? c.getAttribute('data-endnote-number') ?? '').replace(/\s+/g, '').trim() || undefined;
              const nid = c.getAttribute('id') || undefined;
              pushEl(c, 'endnote', target, num, isCustom || undefined, nid);
            } else {
              const lis = Array.from(c.querySelectorAll('li'));
              if (lis.length > 0) {
                for (const li of lis) {
                  const isCustom = li.getAttribute('data-custom-mark') === 'true';
                  const enEl = li.querySelector('.endnote-number');
                  const num = (enEl?.textContent ?? li.getAttribute('data-endnote-number') ?? '').replace(/\s+/g, '').trim() || undefined;
                  const nid = li.getAttribute('id') || undefined;
                  pushEl(li, 'endnote', target, num, isCustom || undefined, nid);
                }
              } else {
                for (const p of Array.from(c.querySelectorAll('p'))) pushEl(p, 'endnote', target);
              }
            }
            continue;
          }
          if (c.matches('p, h1, h2, h3, h4, h5, h6')) {
            flushScope(scope);
            // Check inline textboxes nested inside a paragraph separately.
            const nestedBoxes = Array.from(c.querySelectorAll('[data-docx-textbox]'));
            if (nestedBoxes.length === 0) {
              pushEl(c, 'body', target);
            } else {
              const listMarker = listMarkerText(c);
              const symbols = extractSymbols(c, true);
              const parts: string[] = [];
              const walkP = (node: Node): void => {
                if (node.nodeType === Node.TEXT_NODE) {
                  if (node.nodeValue) parts.push(node.nodeValue);
                  return;
                }
                if (node.nodeType !== Node.ELEMENT_NODE) return;
                const el = node as Element;
                if (el.matches(SKIP_INLINE_SELECTOR) || el.matches('[data-docx-textbox]')) return;
                if (el.hasAttribute('data-docx-tab') || el.localName === 'br') {
                  parts.push(' ');
                  return;
                }
                for (let ch = el.firstChild; ch; ch = ch.nextSibling) walkP(ch);
              };
              walkP(c);
              const text = parts.join('');
              if (text.trim() || listMarker || symbols.length > 0) {
                const snap: ViewerBlockSnap = { kind: 'body', text };
                if (listMarker) snap.listMarker = listMarker;
                if (symbols.length > 0) {
                  snap.symbolCount = symbols.length;
                  snap.symbols = symbols;
                }
                attachFragmentMeta(snap, c);
                target.push(snap);
              }
              for (const tb of nestedBoxes) pushTextbox(tb, target);
            }
            continue;
          }
          if (c.matches('table')) {
            for (const row of Array.from(c.querySelectorAll('tr'))) {
              if (row.closest('table') !== c) continue;
              if (row.matches('[data-docx-repeated-header-row="true"]')) continue;
              const cells = Array.from(row.children).filter((cell) => cell.localName === 'td' || cell.localName === 'th');
              const rowId = row.getAttribute('data-rl-row');
              if (scope && rowId) {
                let openRow = openRowByScope.get(scope);
                if (!openRow || openRow.id !== rowId) {
                  flushScope(scope);
                  openRow = { id: rowId, targetBlocks: target, cells: new Map<number, ViewerBlockSnap[]>(), childScopes: new Set<string>() };
                  openRowByScope.set(scope, openRow);
                }
                cells.forEach((cell, ci) => {
                  const rawCol = cell.getAttribute('data-rl-col');
                  const colKey = rawCol !== null && rawCol !== '' ? Number(rawCol) : ci;
                  let bucket = openRow!.cells.get(colKey);
                  if (!bucket) {
                    bucket = [];
                    openRow!.cells.set(colKey, bucket);
                  }
                  const childScope = `${openRow!.id}:${colKey}`;
                  openRow!.childScopes.add(childScope);
                  walkContent(cell, bucket, childScope);
                });
              } else {
                flushScope(scope);
                for (const cell of cells) walkContent(cell, target, null);
              }
            }
            continue;
          }
          walkContent(c, target, scope);
        }
      };
      walkContent(content, blocks, 'root');
    }

    // Walk promoted body drawing anchors (textboxes lifted directly onto pageBox by PaginationEngine).
    for (const anchor of Array.from(box.querySelectorAll(':scope > [data-docx-drawing-anchor="true"]:not([data-docx-anchor-origin])'))) {
      for (const tb of Array.from(anchor.querySelectorAll('[data-docx-textbox]'))) {
        pushTextbox(tb, blocks);
      }
    }

    for (const fnItem of Array.from(box.querySelectorAll(':scope > .page-footnotes .footnote-item'))) {
      const isCustom = fnItem.getAttribute('data-custom-mark') === 'true';
      const noteId = fnItem.getAttribute('data-footnote-id') || undefined;
      const text = cleanBlockText(fnItem);
      const symbols = extractSymbols(fnItem);
      const numEl = fnItem.querySelector('.footnote-number');
      const noteNumber = (numEl?.textContent ?? '').replace(/\s+/g, '').trim() || undefined;
      if (text.trim() || symbols.length > 0 || noteNumber || isCustom) {
        const snap: ViewerBlockSnap = { kind: 'footnote', text };
        if (symbols.length > 0) {
          snap.symbolCount = symbols.length;
          snap.symbols = symbols;
        }
        if (noteNumber) snap.noteNumber = noteNumber;
        if (noteId) snap.noteId = noteId;
        if (isCustom) snap.customMark = true;
        blocks.push(snap);
      }
    }

    for (const footer of Array.from(box.querySelectorAll(':scope > .page-footer, :scope > [data-docx-anchor-origin="footer"]'))) {
      const text = cleanBlockText(footer);
      if (text.trim()) blocks.push({ kind: 'footer', text });
    }

    let underlinedTabs = 0;
    if (typeof getComputedStyle === 'function') {
      const isRust = root.querySelector('#pagination-container')?.getAttribute('data-docx-renderer') === 'rust';
      const uSelector = isRust ? '[data-docx-tab-underline="true"]' : '[data-docx-tab]';
      for (const uTab of Array.from(box.querySelectorAll<HTMLElement>(uSelector))) {
        if (uTab.closest('.page-header, .page-footer, [data-docx-anchor-origin="header"], [data-docx-anchor-origin="footer"], [data-docx-repeated-header-row="true"]')) continue;
        if (typeof uTab.getBoundingClientRect !== 'function') continue;
        const cs = getComputedStyle(uTab);
        const hasLine = cs.borderBottomStyle !== 'none' || (!isRust && cs.textDecorationLine.includes('underline'));
        if (hasLine && uTab.getBoundingClientRect().width >= 2) {
          underlinedTabs += 1;
        }
      }
    }

    const offPageTexts = measureOffPageTexts(box);

    const pageSnap: ViewerPageSnap = { page, blocks, underlinedTabs };
    if (offPageTexts.length > 0) pageSnap.offPageTexts = offPageTexts;
    if (sectionIndexRaw !== undefined && sectionIndexRaw !== '') {
      const n = Number(sectionIndexRaw);
      if (Number.isFinite(n)) pageSnap.sectionIndex = n;
    }
    if (pageInSectionRaw !== undefined && pageInSectionRaw !== '') {
      const n = Number(pageInSectionRaw);
      if (Number.isFinite(n)) pageSnap.pageInSection = n;
    }
    if (displayedPageNumber) pageSnap.displayedPageNumber = displayedPageNumber;
    if (isSectionFiller) pageSnap.isSectionFiller = true;
    return pageSnap;
  });

  flushScope('root');
  return pages;
}
