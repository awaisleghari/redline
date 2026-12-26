/**
 * Stress test tooling: how close is a redline to the smallest possible one, and how easy is it to read?
 *
 * The right answer is worked out from the two uploads alone: the longest run of words the two have in common, in
 * order. Every other word must be marked and no more need be. (An exact count, by the bit-parallel method, so that
 * two very different 100-page contracts can be measured as well as two similar ones.)
 */
import { DOMParser } from '@xmldom/xmldom';
import { unzip } from '../../src/common/zip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const PART = /^word\/(document\d*|header\d*|footer\d*|footnotes|endnotes)\.xml$/;
type El = Element;
const parse = (bytes: Uint8Array): Document => new DOMParser().parseFromString(new TextDecoder().decode(bytes), 'application/xml') as unknown as Document;
const isW = (n: Node): n is El => n.nodeType === 1 && ((n as El).namespaceURI === W || (n as El).namespaceURI === STRICT);
const WRAPPERS: Record<string, 'ins' | 'del' | 'from' | 'to'> = { ins: 'ins', del: 'del', moveFrom: 'from', moveTo: 'to' };

interface Piece { text: string; mark: '' | 'ins' | 'del' | 'from' | 'to' }

const child = (e: Node, name: string): El | undefined => { for (let n = e.firstChild; n; n = n.nextSibling) if (isW(n) && n.localName === name) return n; return undefined; };
const rowMark = (tr: El): Piece['mark'] => { const pr = child(tr, 'trPr'); return !pr ? '' : child(pr, 'ins') ? 'ins' : child(pr, 'del') ? 'del' : ''; };

/** The paragraphs of a part, each a list of pieces of text with how they are marked. Text boxes are paragraphs of their own. */
function paragraphs(doc: Document): Piece[][] {
  const out: Piece[][] = [];
  const visit = (node: Node, current: Piece[] | undefined, mark: Piece['mark']): void => {
    for (let n = node.firstChild; n; n = n.nextSibling) {
      if (n.nodeType !== 1) continue;
      let next = current;
      let now = mark;
      if (isW(n)) {
        const name = n.localName!;
        // (A text box that is new as a whole, or a row marked as new, marks every word in it that carries no mark of its own.)
        if (name === 'p') { next = []; out.push(next); }
        else if (name === 'tr') now = rowMark(n) || mark;
        else if (name in WRAPPERS) now = WRAPPERS[name]!;
        else if ((name === 't' || name === 'delText') && current) { current.push({ text: n.textContent ?? '', mark: name === 'delText' && !mark ? 'del' : mark }); continue; }
        else if (['tab', 'br', 'cr'].includes(name) && current && isW(n.parentNode!) && (n.parentNode as El).localName === 'r') current.push({ text: ' ', mark });
      }
      visit(n, next, now);
    }
  };
  visit(doc, undefined, '');
  return out;
}

const words = (text: string): string[] => text.split(/[\s\u00a0]+/).filter(Boolean);

/** The words of a clean document, by kind of part. */
async function wordsOf(docx: Uint8Array): Promise<Map<string, string[]>> {
  const out = new Map<string, string[]>();
  for (const [name, bytes] of [...(await unzip(docx))].sort(([a], [b]) => a.localeCompare(b, 'en', { numeric: true }))) {
    if (!PART.test(name)) continue;
    const key = name.replace(/\d*\.xml$/, '');
    const list = out.get(key) ?? [];
    for (const p of paragraphs(parse(bytes))) for (const w of words(p.map((x) => x.text).join(''))) list.push(w);
    out.set(key, list);
  }
  return out;
}

/** Length of the longest common subsequence, 32 positions at a time (Hyyro's bit-parallel recurrence). */
export function commonLength(a: string[], b: string[]): number {
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start++;
  let enda = a.length, endb = b.length;
  while (enda > start && endb > start && a[enda - 1] === b[endb - 1]) { enda--; endb--; }
  const x = a.slice(start, enda), y = b.slice(start, endb);
  const same = start + (a.length - enda);
  if (x.length === 0 || y.length === 0) return same;
  const size = Math.ceil(x.length / 32);
  const where = new Map<string, Uint32Array | number[]>();
  x.forEach((w, i) => { const l = where.get(w) as number[] | undefined; if (l) l.push(i); else where.set(w, [i]); });
  const v = new Uint32Array(size).fill(0xffffffff);
  const mask = new Uint32Array(size);
  for (const w of y) {
    const at = where.get(w) as number[] | undefined;
    if (!at) continue;
    for (const i of at) mask[i >>> 5]! |= 1 << (i & 31);
    let carry = 0;
    for (let k = at[0]! >>> 5; k < size; k++) {
      const vk = v[k]!, u = (vk & mask[k]!) >>> 0;
      const sum = vk + u + carry;
      carry = sum > 0xffffffff ? 1 : 0;
      v[k] = ((sum >>> 0) | (vk & ~mask[k]!)) >>> 0;
    }
    for (const i of at) mask[i >>> 5] = 0;
  }
  let zeros = 0;
  for (let i = 0; i < x.length; i++) if (!((v[i >>> 5]! >>> (i & 31)) & 1)) zeros++;
  return same + zeros;
}

export interface Truth { wordsBefore: number; wordsAfter: number; deleted: number; inserted: number }
export async function truthOf(original: Uint8Array, modified: Uint8Array): Promise<Truth> {
  const a = await wordsOf(original), b = await wordsOf(modified);
  const truth: Truth = { wordsBefore: 0, wordsAfter: 0, deleted: 0, inserted: 0 };
  for (const part of new Set([...a.keys(), ...b.keys()])) {
    const x = a.get(part) ?? [], y = b.get(part) ?? [];
    const common = commonLength(x, y);
    truth.wordsBefore += x.length; truth.wordsAfter += y.length;
    truth.deleted += x.length - common; truth.inserted += y.length - common;
  }
  return truth;
}

export interface Score {
  inserted: number; deleted: number; movedFrom: number; movedTo: number;
  /** Separate marked stretches, and how many unmarked scraps of one or two words stand between two marks (word salad). */
  stretches: number; scraps: number;
  /** Moves shown (named pairs), formatting records on words, on paragraphs, on sections and tables, marks on paragraph ends and rows. */
  moves: number; wordFormat: number; paragraphFormat: number; otherFormat: number; paragraphMarks: number; rowMarks: number;
  /** Everything a reader would see as a change of any kind. */
  anything: number;
}
export async function scoreOf(tracked: Uint8Array): Promise<Score> {
  const s: Score = { inserted: 0, deleted: 0, movedFrom: 0, movedTo: 0, stretches: 0, scraps: 0, moves: 0, wordFormat: 0, paragraphFormat: 0, otherFormat: 0, paragraphMarks: 0, rowMarks: 0, anything: 0 };
  for (const [name, bytes] of await unzip(tracked)) {
    if (!PART.test(name)) continue;
    const doc = parse(bytes);
    for (const p of paragraphs(doc)) {
      let previous: Piece['mark'] | undefined;
      let gap = '', since = false;
      const joined: Piece[] = [];
      for (const piece of p) { const last = joined[joined.length - 1]; if (last && last.mark === piece.mark) last.text += piece.text; else if (piece.text) joined.push({ ...piece }); }
      for (const piece of joined) {
        const n = words(piece.text).length;
        if (piece.mark === 'ins') s.inserted += n; else if (piece.mark === 'del') s.deleted += n; else if (piece.mark === 'from') s.movedFrom += n; else if (piece.mark === 'to') s.movedTo += n;
        if (piece.mark) {
          if (piece.mark !== previous) s.stretches++;
          if (since && gap && words(gap).length > 0 && words(gap).length <= 2) s.scraps++;
          since = true; gap = '';
        } else gap += piece.text;
        previous = piece.mark;
      }
    }
    const count = (tag: string): number => doc.getElementsByTagNameNS(W, tag).length;
    const names = new Set<string>();
    const starts = doc.getElementsByTagNameNS(W, 'moveFromRangeStart');
    for (let i = 0; i < starts.length; i++) names.add((starts.item(i) as El).getAttributeNS(W, 'name') ?? String(i));
    s.moves += names.size;
    s.wordFormat += count('rPrChange'); s.paragraphFormat += count('pPrChange');
    s.otherFormat += ['sectPrChange', 'tblPrChange', 'tblGridChange', 'trPrChange', 'tcPrChange', 'tblPrExChange', 'numberingChange'].reduce((sum, t) => sum + count(t), 0);
    for (const tag of Object.keys(WRAPPERS)) {
      const list = doc.getElementsByTagNameNS(W, tag);
      for (let i = 0; i < list.length; i++) { const parent = (list.item(i) as El).parentNode as El; if (parent.localName === 'rPr') s.paragraphMarks++; else if (parent.localName === 'trPr') s.rowMarks++; else s.anything++; }
    }
    s.rowMarks += count('cellIns') + count('cellDel') + count('cellMerge');
  }
  s.anything += s.wordFormat + s.paragraphFormat + s.otherFormat + s.paragraphMarks + s.rowMarks;
  return s;
}
