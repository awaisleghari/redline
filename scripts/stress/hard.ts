/**
 * Stress test tooling (not part of the product): the edits scripts/corpus/mutate.ts deliberately avoids.
 *
 * mutate.ts edits only plain paragraphs. These edits go where a comparison engine is likely to break: paragraphs with
 * notes, fields and links in them, whole schedules removed, blocks of clauses moved, tables taken apart, a defined
 * term renamed on every page, every quotation mark changed, numbering levels, headers, pictures, page set-up ...
 * Each kind is applied on its own to a contract, so a failure names its cause.
 *
 * `expect` says what a right answer looks like:
 *   'marks'  something visible changed, so the redline must show something
 *   'none'   nothing a reader can see changed, so the redline must show nothing
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { unzip, zip } from '../../src/common/zip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
type El = Element;
type Files = Map<string, Uint8Array>;

export interface HardEdit { docx: Uint8Array; applied: number; notes: string[] }
interface Kind { expect: 'marks' | 'none'; about: string; run: (c: Context) => void | Promise<void> }

const decoder = new TextDecoder();
const encoder = new TextEncoder();
const parse = (bytes: Uint8Array): Document => new DOMParser().parseFromString(decoder.decode(bytes), 'application/xml') as unknown as Document;
const print = (doc: Document): Uint8Array => encoder.encode(new XMLSerializer().serializeToString(doc as never));
const isEl = (n: Node | null): n is El => !!n && n.nodeType === 1;
const isW = (n: Node | null | undefined, name: string): boolean => isEl(n ?? null) && (n as El).namespaceURI === W && (n as El).localName === name;
const kids = (e: Node, name?: string): El[] => {
  const out: El[] = [];
  for (let n = e.firstChild; n; n = n.nextSibling) if (isEl(n) && (!name || isW(n, name))) out.push(n as El);
  return out;
};
const deep = (e: El | Document, name: string, ns = W): El[] => {
  const list = e.getElementsByTagNameNS(ns, name);
  const out: El[] = [];
  for (let i = 0; i < list.length; i++) out.push(list.item(i) as El);
  return out;
};
const up = (e: Node, name: string): El | undefined => {
  for (let n = e.parentNode; n; n = n.parentNode) if (isW(n, name)) return n as El;
  return undefined;
};
const attr = (e: El, name: string): string => e.getAttributeNS(W, name) || e.getAttribute(`w:${name}`) || '';
const text = (e: El): string => deep(e, 't').map((t) => t.textContent ?? '').join('');
const setText = (t: El, value: string): void => {
  while (t.firstChild) t.removeChild(t.firstChild);
  t.appendChild(t.ownerDocument!.createTextNode(value));
  t.setAttribute('xml:space', 'preserve');
};
const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'];
const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
/** Set one property, in the place the file format's rules require. */
function setProperty(owner: El, holder: 'pPr' | 'rPr', name: string, values: Record<string, string> | undefined): void {
  const doc = owner.ownerDocument!;
  let box = kids(owner, holder)[0];
  if (!box) box = owner.insertBefore(doc.createElementNS(W, `w:${holder}`), owner.firstChild) as El;
  for (const old of kids(box, name)) box.removeChild(old);
  if (!values) return;
  const made = doc.createElementNS(W, `w:${name}`);
  for (const [k, v] of Object.entries(values)) made.setAttributeNS(W, `w:${k}`, v);
  const order = holder === 'pPr' ? PPR_ORDER : RPR_ORDER;
  const rank = order.indexOf(name);
  box.insertBefore(made, kids(box).find((k) => k.namespaceURI !== W || order.indexOf(k.localName!) > rank) ?? null);
}

class Context {
  applied = 0;
  notes: string[] = [];
  doc!: Document;
  body!: El;
  main!: string;
  constructor(public files: Files, private random: () => number) {
    this.main = [...files.keys()].find((n) => /^word\/document\d*\.xml$/.test(n))!;
    this.doc = parse(files.get(this.main)!);
    this.body = this.doc.getElementsByTagNameNS(W, 'body').item(0) as El;
    this.notedAtFirst = this.noted();
  }
  int = (n: number): number => Math.floor(this.random() * n);
  pick = <T,>(items: T[]): T | undefined => items[this.int(items.length)];
  some = <T,>(items: T[], n: number): T[] => {
    const pool = [...items];
    const out: T[] = [];
    while (pool.length && out.length < n) out.push(pool.splice(this.int(pool.length), 1)[0]!);
    return out;
  };
  did = (note = ''): void => { this.applied++; if (note && this.notes.length < 12) this.notes.push(note.slice(0, 80)); };
  /** Main-text paragraphs outside text boxes with at least this much text. */
  paras = (least: number): El[] => deep(this.body, 'p').filter((p) => !up(p, 'txbxContent') && !up(p, 'p') && text(p).trim().length >= least);
  tables = (rows: number): El[] => deep(this.body, 'tbl').filter((t) => !up(t, 'tc') && !up(t, 'txbxContent') && kids(t, 'tr').length >= rows);
  /** Consecutive blocks of the main text that can be cut out without leaving half a field, note range or section behind. */
  stretch = (from: number, count: number): El[] | undefined => {
    const blocks = kids(this.body).filter((b) => !isW(b, 'sectPr'));
    const chosen = blocks.slice(from, from + count);
    if (chosen.length < count) return undefined;
    let depth = 0;
    for (const b of chosen) {
      if (!isW(b, 'p') && !isW(b, 'tbl')) return undefined;
      if (deep(b, 'sectPr').length > 0) return undefined;
      for (const f of deep(b, 'fldChar')) {
        const type = attr(f, 'fldCharType');
        depth += type === 'begin' ? 1 : type === 'end' ? -1 : 0;
        if (depth < 0) return undefined;
      }
    }
    return depth === 0 && this.depthBefore(chosen[0]!) === 0 ? chosen : undefined;
  };
  depthBefore = (block: El): number => {
    let depth = 0;
    for (const b of kids(this.body)) {
      if (b === block) return depth;
      for (const f of deep(b, 'fldChar')) { const t = attr(f, 'fldCharType'); depth += t === 'begin' ? 1 : t === 'end' ? -1 : 0; }
    }
    return depth;
  };
  /** Bookmarks and comment ranges must not exist twice, nor be left with one end missing. */
  tidy = (): void => {
    for (const [start, end] of [['bookmarkStart', 'bookmarkEnd'], ['commentRangeStart', 'commentRangeEnd']] as const) {
      const seen = new Set<string>();
      for (const s of deep(this.doc, start)) { const id = attr(s, 'id'); if (seen.has(id)) s.parentNode!.removeChild(s); else seen.add(id); }
      const ends = new Set<string>();
      for (const e of deep(this.doc, end)) { const id = attr(e, 'id'); if (!seen.has(id) || ends.has(id)) e.parentNode!.removeChild(e); else ends.add(id); }
      for (const s of deep(this.doc, start)) if (!ends.has(attr(s, 'id'))) s.parentNode!.removeChild(s);
    }
  };
  /** Change one word of a piece of text; keeps everything round it. */
  changeWord = (scope: El): boolean => {
    const ts = deep(scope, 't').filter((t) => /[A-Za-z]{4,}/.test(t.textContent ?? '') && !up(t, 'txbxContent'));
    const t = this.pick(ts);
    if (!t) return false;
    const value = t.textContent ?? '';
    const words = [...value.matchAll(/[A-Za-z]{4,}/g)];
    const w = this.pick(words)!;
    const into = this.pick(['forthwith', 'mutatis', 'aggregate', 'covenant', 'warranty'].filter((x) => x !== w[0].toLowerCase()))!;
    setText(t, value.slice(0, w.index) + into + value.slice(w.index! + w[0].length));
    this.did(`${w[0]} -> ${into}`);
    return true;
  };
  /** The notes the document refers to, as "footnote 3". */
  private noted = (): Set<string> => new Set((['footnote', 'endnote'] as const).flatMap((k) => deep(this.doc, `${k}Reference`).map((r) => `${k} ${attr(r, 'id')}`)));
  private readonly notedAtFirst: Set<string>;
  save = (): void => {
    // Word takes a note away with the last mark that refers to it.
    const now = this.noted();
    for (const kind of ['footnote', 'endnote'] as const) {
      const bytes = this.files.get(`word/${kind}s.xml`);
      const gone = [...this.notedAtFirst].filter((n) => n.startsWith(kind) && !now.has(n)).map((n) => n.split(' ')[1]!);
      if (!bytes || !gone.length) continue;
      const notes = parse(bytes);
      for (const n of deep(notes, kind)) if (gone.includes(attr(n, 'id'))) n.parentNode!.removeChild(n);
      this.files.set(`word/${kind}s.xml`, print(notes));
    }
    this.files.set(this.main, print(this.doc));
  };
}

const has = (p: El, ...names: string[]): boolean => names.some((n) => deep(p, n).length > 0);
/** Every piece of text in the document, its headers and its notes, changed by a rule. */
function everywhere(c: Context, change: (value: string) => string): void {
  for (const [name, bytes] of c.files) {
    if (!/^word\/(document\d*|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name)) continue;
    const doc = name === c.main ? c.doc : parse(bytes);
    let touched = false;
    for (const t of deep(doc, 't')) {
      const before = t.textContent ?? '';
      const after = change(before);
      if (after !== before) { setText(t, after); touched = true; c.applied++; }
    }
    if (touched && name !== c.main) c.files.set(name, print(doc));
  }
}

export const KINDS: Record<string, Kind> = {
  'word changed in a paragraph with a footnote mark': { expect: 'marks', about: 'the words round a footnote number', run: (c) => { for (const p of c.some(c.paras(30).filter((p) => has(p, 'footnoteReference')), 8)) c.changeWord(p); } },
  'word changed in a paragraph with a cross-reference': { expect: 'marks', about: 'fields such as "clause 7.2" that Word updates itself', run: (c) => { for (const p of c.some(c.paras(30).filter((p) => has(p, 'fldChar', 'fldSimple')), 10)) c.changeWord(p); } },
  'word changed in a paragraph with a link': { expect: 'marks', about: 'web and internal links', run: (c) => { for (const p of c.some(c.paras(30).filter((p) => has(p, 'hyperlink')), 8)) c.changeWord(p); } },
  'cross-reference number changed': {
    expect: 'marks', about: 'the shown result of a field, e.g. 7.2 becoming 8.2', run: (c) => {
      const results: El[] = [];
      for (const p of c.paras(10)) {
        let state = 0;
        for (const r of deep(p, 'r')) {
          for (const k of kids(r)) {
            if (isW(k, 'fldChar')) { const t = attr(k, 'fldCharType'); state = t === 'begin' ? 1 : t === 'separate' && state === 1 ? 2 : 0; }
            else if (state === 2 && isW(k, 't') && /\d/.test(k.textContent ?? '')) results.push(k);
          }
        }
      }
      for (const t of c.some(results, 10)) { setText(t, (t.textContent ?? '').replace(/\d+/, (d) => String(Number(d) + 1))); c.did(t.textContent ?? ''); }
    },
  },
  'every page number in the table of contents changed': {
    expect: 'marks', about: 'a refreshed table of contents', run: (c) => {
      for (const p of c.paras(4).filter((p) => /^TOC/i.test(attr(deep(p, 'pStyle')[0] ?? p, 'val')))) {
        const last = deep(p, 't').pop();
        if (last && /^\d+$/.test(last.textContent ?? '')) { setText(last, String(Number(last.textContent) + 1)); c.did(); }
      }
    },
  },
  'paragraph with a footnote deleted': { expect: 'marks', about: 'the note goes with it', run: (c) => { for (const p of c.some(c.paras(20).filter((p) => has(p, 'footnoteReference') && !has(p, 'fldChar', 'sectPr') && kids(p.parentNode!, 'p').length > 2), 3)) { c.did(text(p)); p.parentNode!.removeChild(p); } c.tidy(); } },
  'new footnote added': {
    expect: 'marks', about: 'a note that did not exist before', run: (c) => {
      const bytes = c.files.get('word/footnotes.xml');
      if (!bytes) return;
      const notes = parse(bytes);
      const all = deep(notes, 'footnote');
      const model = all.find((n) => !attr(n, 'type') && text(n).length > 5);
      if (!model) return;
      let next = Math.max(...all.map((n) => Number(attr(n, 'id')))) + 1;
      const reference = deep(c.body, 'footnoteReference')[0];
      const markRun = reference && up(reference, 'r');
      if (!markRun) return;
      for (const p of c.some(c.paras(60).filter((p) => !has(p, 'fldChar', 'footnoteReference')), 3)) {
        const note = model.cloneNode(true) as El;
        note.setAttribute('w:id', String(next));
        const ts = deep(note, 't');
        ts.forEach((t, i) => setText(t, i === 0 ? ' Added by the stress test: see also the interpretation clause.' : ''));
        model.parentNode!.appendChild(note);
        const run = markRun.cloneNode(true) as El;
        deep(run, 'footnoteReference')[0]!.setAttribute('w:id', String(next));
        for (const k of kids(run)) if (!isW(k, 'rPr') && !isW(k, 'footnoteReference')) run.removeChild(k);
        p.appendChild(run);
        next++;
        c.did();
      }
      c.files.set('word/footnotes.xml', print(notes));
    },
  },
  'footnote text rewritten': { expect: 'marks', about: 'only the note changed', run: (c) => { const b = c.files.get('word/footnotes.xml'); if (!b) return; const d = parse(b); for (const n of c.some(deep(d, 'footnote').filter((n) => !attr(n, 'type') && /[A-Za-z]{4}/.test(text(n))), 5)) c.changeWord(n); c.files.set('word/footnotes.xml', print(d)); } },
  'whole table deleted': { expect: 'marks', about: '', run: (c) => { for (const t of c.some(c.tables(2).filter((t) => t.parentNode === c.body && !has(t, 'fldChar')), 1)) { c.did(text(t)); t.parentNode!.removeChild(t); } c.tidy(); } },
  'whole table moved': {
    expect: 'marks', about: '', run: (c) => {
      const t = c.pick(c.tables(3).filter((t) => t.parentNode === c.body && !has(t, 'fldChar')));
      const targets = c.paras(60).filter((p) => p.parentNode === c.body && c.depthBefore(p) === 0);
      const at = c.pick(targets);
      if (!t || !at) return;
      c.body.removeChild(t); c.body.insertBefore(t, at); c.did(text(t));
    },
  },
  'table column added': {
    expect: 'marks', about: '', run: (c) => {
      for (const t of c.some(c.tables(2).filter((t) => !has(t, 'gridSpan', 'vMerge', 'tbl', 'sdt', 'fldChar', 'footnoteReference', 'bookmarkStart') && new Set(kids(t, 'tr').map((r) => kids(r, 'tc').length)).size === 1 && kids(kids(t, 'tr')[0]!, 'tc').length >= 2), 2)) {
        const grid = kids(t, 'tblGrid')[0];
        const cols = grid ? kids(grid, 'gridCol') : [];
        if (cols.length) grid!.insertBefore(cols[cols.length - 1]!.cloneNode(true), null);
        kids(t, 'tr').forEach((r, i) => {
          const cells = kids(r, 'tc');
          const fresh = cells[cells.length - 1]!.cloneNode(true) as El;
          deep(fresh, 't').forEach((x, j) => setText(x, j === 0 ? `Added ${i + 1}` : ''));
          r.appendChild(fresh);
        });
        c.did();
      }
    },
  },
  'table column removed': {
    expect: 'marks', about: '', run: (c) => {
      for (const t of c.some(c.tables(2).filter((t) => !has(t, 'gridSpan', 'vMerge', 'tbl', 'sdt', 'fldChar', 'footnoteReference', 'bookmarkStart') && new Set(kids(t, 'tr').map((r) => kids(r, 'tc').length)).size === 1 && kids(kids(t, 'tr')[0]!, 'tc').length >= 3 && text(t).length > 30), 2)) {
        const n = kids(kids(t, 'tr')[0]!, 'tc').length;
        const at = 1 + c.int(n - 1);
        const grid = kids(t, 'tblGrid')[0];
        const col = grid && kids(grid, 'gridCol')[at];
        if (col) grid.removeChild(col);
        for (const r of kids(t, 'tr')) r.removeChild(kids(r, 'tc')[at]!);
        c.did();
      }
    },
  },
  'two table cells merged': {
    expect: 'marks', about: 'the second cell and its words go', run: (c) => {
      for (const t of c.some(c.tables(2).filter((t) => !has(t, 'gridSpan', 'vMerge', 'tbl', 'sdt', 'fldChar', 'bookmarkStart')), 2)) {
        const r = c.pick(kids(t, 'tr').filter((r) => kids(r, 'tc').length >= 2 && text(kids(r, 'tc')[1]!).trim().length > 2));
        if (!r) continue;
        const [first, second] = kids(r, 'tc') as [El, El];
        const doc = r.ownerDocument!;
        let tcPr = kids(first, 'tcPr')[0];
        if (!tcPr) tcPr = first.insertBefore(doc.createElementNS(W, 'w:tcPr'), first.firstChild) as El;
        const span = doc.createElementNS(W, 'w:gridSpan');
        span.setAttributeNS(W, 'w:val', '2');
        const width = kids(tcPr, 'tcW')[0];
        tcPr.insertBefore(span, width ? width.nextSibling : tcPr.firstChild);
        c.did(text(second)); r.removeChild(second);
      }
    },
  },
  'word changed in a merged or nested table cell': { expect: 'marks', about: '', run: (c) => { const cells = deep(c.body, 'tc').filter((x) => !up(x, 'txbxContent') && (kids(kids(x, 'tcPr')[0] ?? x, 'gridSpan').length > 0 || !!up(up(x, 'tbl') ?? x, 'tc')) && /[A-Za-z]{4}/.test(text(x))); for (const x of c.some(cells, 8)) c.changeWord(x); } },
  'table rows reordered': { expect: 'marks', about: '', run: (c) => { for (const t of c.some(c.tables(5).filter((t) => !has(t, 'vMerge', 'tbl', 'fldChar', 'sdt')), 1)) { const rows = kids(t, 'tr'); const r = rows[1]!; if (text(r).trim().length < 4) continue; t.removeChild(r); t.insertBefore(r, rows[rows.length - 1]!.nextSibling); c.did(text(r)); } } },
  'fifteen consecutive blocks deleted (a schedule removed)': {
    expect: 'marks', about: '', run: (c) => {
      const total = kids(c.body).length;
      for (let tries = 0; tries < 60 && !c.applied; tries++) { const s = c.stretch(c.int(Math.max(1, total - 16)), 15); if (s && s.map(text).join('').length > 400) { c.did(text(s[0]!)); for (const b of s) c.body.removeChild(b); } }
      c.tidy();
    },
  },
  'six consecutive clauses moved together': {
    expect: 'marks', about: 'a clause with its sub-clauses', run: (c) => {
      const total = kids(c.body).length;
      for (let tries = 0; tries < 80 && !c.applied; tries++) {
        const from = c.int(Math.max(1, total - 8));
        const s = c.stretch(from, 6);
        if (!s || s.some((b) => !isW(b, 'p')) || s.map(text).join('').length < 500) continue;
        const targets = kids(c.body, 'p').filter((p) => !s.includes(p) && c.depthBefore(p) === 0 && Math.abs(kids(c.body).indexOf(p) - from) > 25 && !has(p, 'sectPr'));
        const at = c.pick(targets);
        if (!at) continue;
        for (const b of s) { c.body.removeChild(b); c.body.insertBefore(b, at); }
        c.did(text(s[0]!));
      }
    },
  },
  'neighbouring clauses swapped': { expect: 'marks', about: '', run: (c) => { for (const p of c.some(c.paras(80).filter((p) => p.parentNode === c.body && !has(p, 'fldChar', 'sectPr')), 12)) { let s = p.nextSibling; while (s && !isEl(s)) s = s.nextSibling; const n = s as El | null; if (n && isW(n, 'p') && text(n).length > 60 && !has(n, 'fldChar', 'sectPr') && c.applied < 4) { c.body.removeChild(n); c.body.insertBefore(n, p); c.did(text(p)); } } } },
  'defined term renamed throughout': {
    expect: 'marks', about: 'hundreds of one-word changes', run: (c) => {
      const all = c.paras(1).map(text).join(' ');
      const terms = ['Supplier', 'Contractor', 'Borrower', 'Lender', 'Purchaser', 'Employer', 'Tenant', 'Landlord', 'Lessee', 'Bidder', 'Consultant', 'Buyer', 'Company', 'Customer', 'Department', 'Client', 'Recipient', 'Sponsor', 'Investor', 'Institution'];
      const best = terms.map((t) => [t, all.split(t).length - 1] as const).sort((a, b) => b[1] - a[1])[0]!;
      if (best[1] < 10) return;
      everywhere(c, (v) => v.replaceAll(best[0], 'Counterparty')); c.notes.push(`${best[0]} -> Counterparty`);
    },
  },
  'every quotation mark and apostrophe changed': { expect: 'marks', about: 'curly to straight', run: (c) => everywhere(c, (v) => v.replace(/[\u2018\u2019]/g, "'").replace(/[\u201c\u201d]/g, '"')) },
  'double spaces made single': { expect: 'marks', about: '', run: (c) => everywhere(c, (v) => v.replace(/(\S) {2,}(\S)/g, '$1 $2')) },
  'ordinary spaces made non-breaking': { expect: 'marks', about: 'a real character change Word also reports', run: (c) => { for (const p of c.some(c.paras(40), 10)) { const t = c.pick(deep(p, 't').filter((t) => / \d/.test(t.textContent ?? ''))); if (t) { setText(t, (t.textContent ?? '').replace(/ (\d)/, '\u00a0$1')); c.did(); } } } },
  'capitals changed': { expect: 'marks', about: 'Agreement to AGREEMENT', run: (c) => { for (const p of c.some(c.paras(40), 10)) { const t = c.pick(deep(p, 't').filter((t) => /[a-z]{5,}/.test(t.textContent ?? ''))); if (t) { setText(t, (t.textContent ?? '').replace(/[a-z]{5,}/, (w) => w.toUpperCase())); c.did(); } } } },
  'other alphabets and emoji inserted': { expect: 'marks', about: 'Arabic, Chinese, accents, emoji', run: (c) => { const bits = ['\u0627\u0644\u0639\u0642\u062f', '\u5408\u540c\u6761\u6b3e', 'Soci\u00e9t\u00e9 a\u0300 re\u0301sume\u0301', '\ud83d\udcdd\ud83c\uddec\ud83c\udde7', '\u00a35,000\u201310,000', '\u00a71.2\u2011A']; for (const p of c.some(c.paras(40), 6)) { const t = c.pick(deep(p, 't').filter((t) => / /.test(t.textContent ?? ''))); if (t) { setText(t, (t.textContent ?? '').replace(' ', ` ${bits[c.applied % bits.length]} `)); c.did(); } } } },
  'numbering level changed': { expect: 'marks', about: 'a sub-clause promoted or demoted', run: (c) => { for (const p of c.some(c.paras(20).filter((p) => kids(kids(kids(p, 'pPr')[0] ?? p, 'numPr')[0] ?? p, 'ilvl').length > 0), 5)) { const l = deep(p, 'ilvl')[0]!; const v = Number(attr(l, 'val')); l.setAttributeNS(W, 'w:val', String(v === 0 ? 1 : v - 1)); c.did(text(p)); } } },
  'numbering removed from clauses': { expect: 'marks', about: '', run: (c) => { for (const p of c.some(c.paras(20).filter((p) => kids(kids(p, 'pPr')[0] ?? p, 'numPr').length > 0), 5)) { const n = kids(kids(p, 'pPr')[0]!, 'numPr')[0]!; n.parentNode!.removeChild(n); c.did(text(p)); } } },
  'paragraph style changed': { expect: 'marks', about: 'e.g. a heading made ordinary text', run: (c) => { const styled = c.paras(15).filter((p) => deep(p, 'pStyle').length > 0 && !/^TOC/i.test(attr(deep(p, 'pStyle')[0]!, 'val'))); const names = [...new Set(styled.map((p) => attr(deep(p, 'pStyle')[0]!, 'val')))]; if (names.length < 2) return; for (const p of c.some(styled, 5)) { const s = deep(p, 'pStyle')[0]!; s.setAttributeNS(W, 'w:val', c.pick(names.filter((n) => n !== attr(s, 'val')))!); c.did(text(p)); } } },
  'font, size and colour changed': { expect: 'marks', about: '', run: (c) => { for (const p of c.some(c.paras(40), 9)) { const r = c.pick(deep(p, 'r').filter((r) => text(r).trim().length > 8)); if (!r) continue; const [n, v] = ([['sz', { val: '40' }], ['color', { val: 'C00000' }], ['rFonts', { ascii: 'Courier New', hAnsi: 'Courier New' }], ['highlight', { val: 'yellow' }], ['strike', {}], ['vertAlign', { val: 'superscript' }]] as [string, Record<string, string>][])[c.applied % 6]!; setProperty(r, 'rPr', n, v); c.did(`${n}: ${text(r)}`); } } },
  'whole paragraphs made bold': { expect: 'marks', about: '', run: (c) => { for (const p of c.some(c.paras(60), 5)) { for (const r of deep(p, 'r')) setProperty(r, 'rPr', 'b', {}); c.did(text(p)); } } },
  'indents and spacing changed': { expect: 'marks', about: '', run: (c) => { for (const p of c.some(c.paras(40), 6)) { setProperty(p, 'pPr', c.applied % 2 ? 'ind' : 'spacing', c.applied % 2 ? { left: '2160' } : { before: '720', after: '720' }); c.did(text(p)); } } },
  'header and footer text changed': { expect: 'marks', about: '', run: (c) => { for (const [n, b] of [...c.files]) { if (!/^word\/(header|footer)\d*\.xml$/.test(n)) continue; const d = parse(b); if (c.changeWord(d.documentElement as unknown as El)) c.files.set(n, print(d)); } } },
  'page turned to landscape and margins changed': { expect: 'marks', about: 'last section', run: (c) => { const s = kids(c.body, 'sectPr')[0]; const size = s && kids(s, 'pgSz')[0]; const mar = s && kids(s, 'pgMar')[0]; if (!size || !mar) return; const w = attr(size, 'w'), h = attr(size, 'h'); size.setAttributeNS(W, 'w:w', h); size.setAttributeNS(W, 'w:h', w); if (attr(size, 'orient') === 'landscape') size.removeAttributeNS(W, 'orient'); else size.setAttributeNS(W, 'w:orient', 'landscape'); mar.setAttributeNS(W, 'w:left', '720'); c.did(); } },
  'section break removed': { expect: 'marks', about: '', run: (c) => { const s = c.pick(deep(c.body, 'sectPr').filter((s) => isW(s.parentNode, 'pPr'))); if (s) { s.parentNode!.removeChild(s); c.did(); } } },
  'picture removed': { expect: 'marks', about: '', run: (c) => { const r = c.pick(deep(c.body, 'r').filter((r) => !up(r, 'txbxContent') && !has(r, 'txbxContent', 'fldChar') && has(r, 'drawing') && !up(r, 'r'))); if (r) { r.parentNode!.removeChild(r); c.did(); } } },
  'text box words changed': {
    expect: 'marks', about: 'both stored copies, as Word does', run: (c) => {
      const groups = new Map<Node, El[]>();
      for (const b of deep(c.body, 'txbxContent')) { let top: Node = b; for (let n: Node | null = b; n; n = n.parentNode) if (isW(n, 'r')) top = n; groups.set(top, [...(groups.get(top) ?? []), b]); }
      for (const [, boxes] of c.some([...groups], 4)) {
        const word = /[A-Za-z]{5,}/.exec(deep(boxes[0]!, 't').map((t) => t.textContent ?? '').join(' '))?.[0];
        if (!word) continue;
        let hit = false;
        for (const b of boxes) { const t = deep(b, 't').find((t) => (t.textContent ?? '').includes(word)); if (t) { setText(t, (t.textContent ?? '').replace(word, 'Covenantor')); hit = true; } }
        if (hit) c.did(word);
      }
    },
  },
  'words changed inside content controls': { expect: 'marks', about: 'the fill-in boxes of a form', run: (c) => { for (const s of c.some(deep(c.body, 'sdtContent').filter((s) => !up(s, 'sdtContent') && !up(s, 'txbxContent') && /[A-Za-z]{4}/.test(text(s)) && !kids(s.parentNode as El, 'sdtPr').some((k) => /TOC|Table of Contents/.test(new XMLSerializer().serializeToString(k as never)))), 5)) c.changeWord(s); } },
  'link pointed somewhere else': {
    expect: 'marks', about: 'same words, different address', run: (c) => {
      const name = c.main.replace('word/', 'word/_rels/') + '.rels';
      const b = c.files.get(name); if (!b) return;
      const d = parse(b); const rels = d.getElementsByTagName('Relationship');
      for (let i = 0; i < rels.length && c.applied < 2; i++) { const r = rels.item(i)!; if ((r.getAttribute('Type') ?? '').endsWith('/hyperlink') && /^http/.test(r.getAttribute('Target') ?? '') && new XMLSerializer().serializeToString(c.doc as never).includes(`"${r.getAttribute('Id')}"`)) { r.setAttribute('Target', 'https://example.com/changed'); c.did(); } }
      c.files.set(name, print(d));
    },
  },
  // ---- nothing a reader can see has changed ----
  'text cut into different pieces, nothing changed': {
    expect: 'none', about: 'what Word does to a file each time it is saved', run: (c) => {
      for (const p of c.some(c.paras(40), 400)) {
        for (const r of deep(p, 'r')) {
          const inner = kids(r).filter((k) => !isW(k, 'rPr'));
          if (inner.length !== 1 || !isW(inner[0]!, 't') || up(r, 'txbxContent')) continue;
          const v = inner[0]!.textContent ?? ''; if (v.length < 12) continue;
          const at = 3 + c.int(v.length - 6);
          if (/[\ud800-\udbff]/.test(v[at - 1]!)) continue;
          const second = r.cloneNode(true) as El;
          setText(inner[0]!, v.slice(0, at)); setText(kids(second, 't')[0]!, v.slice(at));
          r.setAttributeNS(W, 'w:rsidR', '00AB12CD');
          r.parentNode!.insertBefore(second, r.nextSibling);
          c.applied++;
        }
      }
    },
  },
  'bookmarks renumbered and spelling marks removed, nothing changed': { expect: 'none', about: '', run: (c) => { for (const tag of ['bookmarkStart', 'bookmarkEnd']) for (const b of deep(c.doc, tag)) { b.setAttributeNS(W, 'w:id', String(Number(attr(b, 'id')) + 50000)); c.applied++; } for (const e of deep(c.doc, 'proofErr')) { e.parentNode!.removeChild(e); c.applied++; } for (const e of deep(c.doc, 'lastRenderedPageBreak')) { e.parentNode!.removeChild(e); c.applied++; } } },
};

function generator(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Apply one or more kinds of hard edit. Kinds the document cannot take are left out. */
export async function harden(original: Uint8Array, kinds: string[], seed: number): Promise<HardEdit> {
  const context = new Context(await unzip(original), generator(seed));
  for (const kind of kinds) await KINDS[kind]!.run(context);
  context.save();
  return { docx: await zip(context.files), applied: context.applied, notes: context.notes };
}
void R;
