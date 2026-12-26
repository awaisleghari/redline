/**
 * Stress test tooling: checks the Checker on real contracts. Takes redlines the Checker has passed, spoils each in one
 * known way at a random place, and records whether the Checker notices.
 *
 * `must` says whether the Checker claims to catch this kind of damage (PLAN.md: "What the Checker verifies" and the
 * decisions log). The others are there to show where its promise ends, so that nobody relies on it for more than it
 * does. One of them stands between the two: Word's rules on the order of elements. The plan promises that every output
 * is valid by them, but that is tested on our own documents before release, not on the user's own redline in the page.
 *
 * Usage: npx tsx scripts/stress/sabotage.ts <folder of pair folders> <results.jsonl> <shard> <shards> [contracts=40]
 */
import { appendFileSync, existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { checkStaticRedline, checkTrackedChanges, createUploadCache } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
type El = Element;
const [folder, results, shard = '0', shards = '1', limit = '40'] = process.argv.slice(2);
const decoder = new TextDecoder(), encoder = new TextEncoder();
const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '26 December 2026 at 12:00 (UTC+00:00)' };
let state = 1;
const random = (): number => { state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff; return state / 0x7fffffff; };
const pick = <T,>(items: T[]): T | undefined => items[Math.floor(random() * items.length)];

const isW = (n: Node | null | undefined, name: string): boolean => !!n && n.nodeType === 1 && (n as El).namespaceURI === W && (n as El).localName === name;
const deep = (e: El | Document, name: string): El[] => { const l = e.getElementsByTagNameNS(W, name); return Array.from({ length: l.length }, (_, i) => l.item(i) as El); };
const kids = (e: Node, name: string): El[] => { const out: El[] = []; for (let n = e.firstChild; n; n = n.nextSibling) if (isW(n, name)) out.push(n as El); return out; };
const up = (e: Node, ...names: string[]): boolean => { for (let n = e.parentNode; n; n = n.parentNode) if (names.some((x) => isW(n, x))) return true; return false; };
const CHANGED = ['ins', 'del', 'moveFrom', 'moveTo'];
const say = (t: El, value: string): boolean => { if (value === t.textContent) return false; while (t.firstChild) t.removeChild(t.firstChild); t.appendChild(t.ownerDocument!.createTextNode(value)); t.setAttribute('xml:space', 'preserve'); return true; };
/** Unmarked text of the main text with something in it that matches. */
const plain = (d: Document, like: RegExp): El | undefined => pick(deep(d, 't').filter((t) => like.test(t.textContent ?? '') && !up(t, ...CHANGED, 'txbxContent', 'hyperlink')));
const swap = (t: El | undefined, like: RegExp, into: string | ((m: string) => string)): boolean => !!t && say(t, (t.textContent ?? '').replace(like, into as never));
const drop = (e: El | undefined): boolean => !!e && !!e.parentNode && !!e.parentNode.removeChild(e);
const unwrap = (e: El | undefined): boolean => { if (!e) return false; while (e.firstChild) e.parentNode!.insertBefore(e.firstChild, e); return drop(e); };
const digit = (m: string): string => String((Number(m) + 1) % 10);
const withRuns = (d: Document, name: string): El[] => deep(d, name).filter((e) => !isW(e.parentNode, 'rPr') && !isW(e.parentNode, 'trPr') && deep(e, 'r').length > 0 && (e.textContent ?? '').trim().length > 2);
/** In a table row that is marked as new itself: there the marks inside make no difference to the outcome. */
const inNewRow = (e: El): boolean => { for (let n = e.parentNode; n; n = n.parentNode) if (isW(n, 'tr') && kids(n, 'trPr').some((t) => kids(t, 'ins').length > 0)) return true; return false; };
const setLook = (d: Document, t: El | undefined, name: string, attrs: Record<string, string> | null): boolean => {
  const run = t?.parentNode as El | undefined; if (!run) return false;
  let box = kids(run, 'rPr')[0]; if (!box) box = run.insertBefore(d.createElementNS(W, 'w:rPr'), run.firstChild) as El;
  const had = kids(box, name)[0];
  if (attrs === null) return !!had && drop(had);
  if (had) drop(had);
  const e = d.createElementNS(W, `w:${name}`); for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, `w:${k}`, v);
  const order = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'color', 'spacing', 'sz', 'szCs', 'highlight', 'u', 'vertAlign', 'lang', 'rPrChange'];
  let before: Node | null = null;
  for (let n = box.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && order.indexOf((n as El).localName!) > order.indexOf(name)) { before = n; break; }
  box.insertBefore(e, before); return true;
};

type Files = Map<string, Uint8Array>;
interface Damage { must: boolean; on: 'tracked' | 'static' | 'both'; do: (d: Document, f: Files) => boolean }
const inPart = (f: Files, like: RegExp, change: (d: Document) => boolean): boolean => {
  for (const name of [...f.keys()].filter((n) => like.test(n)).sort(() => random() - 0.5)) {
    const d = new DOMParser().parseFromString(decoder.decode(f.get(name)!), 'application/xml') as unknown as Document;
    if (change(d)) { f.set(name, encoder.encode(new XMLSerializer().serializeToString(d as never))); return true; }
  }
  return false;
};
/** Paragraphs with words, still there in the new text, that set their own list. */
const numbered = (d: Document): El[] => deep(d, 'numPr').filter((x) => isW(x.parentNode, 'pPr') && !up(x, 'pPrChange', 'txbxContent') && kids(x, 'numId')[0]?.getAttributeNS(W, 'val') !== '0' && deep(x.parentNode!.parentNode as El, 't').some((t) => /\w{4}/.test(t.textContent ?? '') && !up(t, ...CHANGED) && !deep(t.parentNode as El, 'color').length));
/** How the levels of a paragraph's list are written: "decimal (%1)" and so on; '' for a level that prints no number. */
const levels = (f: Files, numPr: El): string[] => {
  const x = decoder.decode(f.get('word/numbering.xml') ?? new Uint8Array()), id = kids(numPr, 'numId')[0]?.getAttributeNS(W, 'val');
  const num = new RegExp(`<w:num [^>]*w:numId="${id}"[^>]*>(?:(?!</w:num>)[^])*`).exec(x)?.[0] ?? '', a = /abstractNumId w:val="(\d+)"/.exec(num)?.[1];
  const list = new RegExp(`<w:abstractNum [^>]*w:abstractNumId="${a}"(?:(?!</w:abstractNum>)[^])*`).exec(x)?.[0] ?? '';
  if (num.includes('lvlOverride')) return [];
  return [...list.matchAll(/<w:lvl [^]*?<\/w:lvl>/g)].map(([l]) => { const k = /numFmt w:val="(\w+)"/.exec(l)?.[1], t = /lvlText w:val="([^"]*)"/.exec(l)?.[1] ?? ''; return k && k !== 'none' && k !== 'bullet' && t.includes('%') ? `${k} ${t.replace(/\d/g, '')}` : ''; });
};
const RED = /^(FF0000)$/i, BLUE = /^(0000FF)$/i;
const coloured = (d: Document, like: RegExp): El[] => deep(d, 'color').filter((c) => like.test(c.getAttributeNS(W, 'val') ?? '') && isW(c.parentNode, 'rPr') && isW(c.parentNode!.parentNode, 'r') && /\w{3}/.test(c.parentNode!.parentNode!.textContent ?? '')).slice(12);

export const DAMAGE: Record<string, Damage> = {
  'word missing from unchanged text': { must: true, on: 'both', do: (d) => swap(plain(d, /\w \w{3,} \w/), /(\w) \w{3,} (\w)/, '$1 $2') },
  'digit altered in unchanged text': { must: true, on: 'both', do: (d) => swap(plain(d, /\d/), /\d/, digit) },
  '"not" slipped into unchanged text': { must: true, on: 'both', do: (d) => swap(plain(d, /\b(shall|may|will|is) /), /\b(shall|may|will|is) /, '$1 not ') },
  'capital letter altered': { must: true, on: 'both', do: (d) => swap(plain(d, /\b[A-Z][a-z]{3,}/), /\b[A-Z](?=[a-z]{3,})/, (m) => m.toLowerCase()) },
  'one space lost': { must: true, on: 'both', do: (d) => swap(plain(d, /\w \w/), /(\w) (\w)/, '$1$2') },
  'full stop lost': { must: true, on: 'both', do: (d) => swap(plain(d, /\w\.$/), /\.$/, '') },
  'whole unchanged paragraph missing': { must: true, on: 'both', do: (d) => drop(pick(deep(d, 'p').filter((p) => (p.textContent ?? '').length > 40 && deep(p, 't').every((t) => !up(t, ...CHANGED)) && kids(p.parentNode!, 'p').length > 2 && deep(p, 'sectPr').length === 0))) },
  'unchanged paragraph duplicated': { must: true, on: 'both', do: (d) => { const p = pick(deep(d, 'p').filter((x) => (x.textContent ?? '').length > 40 && deep(x, 'sectPr').length === 0 && deep(x, 'bookmarkStart').length === 0)); return !!p && !!p.parentNode!.insertBefore(p.cloneNode(true), p); } },
  'words of two table cells exchanged': { must: true, on: 'both', do: (d) => { const r = pick(deep(d, 'tr').filter((x) => kids(x, 'tc').length > 1 && deep(x, 'tbl').length === 0 && kids(x, 'tc')[0]!.textContent !== kids(x, 'tc')[1]!.textContent)); if (!r) return false; const [a, b] = kids(r, 'tc') as [El, El]; const pa = kids(a, 'p'), pb = kids(b, 'p'); for (const p of pb) a.appendChild(p); for (const p of pa) b.appendChild(p); return true; } },
  'word altered in a footnote': { must: true, on: 'both', do: (_, f) => inPart(f, /word\/footnotes\.xml$/, (n) => swap(plain(n, /[a-z]{5}/), /[a-z]{5,}/, 'altered')) },
  'word altered in a header or footer': { must: true, on: 'both', do: (_, f) => inPart(f, /word\/(header|footer)\d*\.xml$/, (n) => swap(plain(n, /[A-Za-z]{4}/), /[A-Za-z]{4,}/, 'altered')) },
  'word altered in a text box': { must: true, on: 'both', do: (d) => { const t = pick(deep(d, 't').filter((x) => up(x, 'txbxContent') && /[A-Za-z]{4}/.test(x.textContent ?? ''))); return swap(t, /[A-Za-z]{4,}/, 'altered'); } },
  'insertion shown as ordinary text': { must: true, on: 'tracked', do: (d) => unwrap(pick(withRuns(d, 'ins').filter((e) => !inNewRow(e)))) },
  'deletion left out without a trace': { must: true, on: 'tracked', do: (d) => drop(pick(withRuns(d, 'del'))) },
  'digit altered inside a deletion': { must: true, on: 'tracked', do: (d) => swap(pick(deep(d, 'delText').filter((t) => /\d/.test(t.textContent ?? ''))), /\d/, digit) },
  'word altered inside an insertion': { must: true, on: 'tracked', do: (d) => { const t = pick(withRuns(d, 'ins').flatMap((e) => deep(e, 't')).filter((x) => /[a-z]{4}/.test(x.textContent ?? ''))); return swap(t, /[a-z]{4,}/, 'altered'); } },
  'one end of a move lost': { must: true, on: 'tracked', do: (d) => drop(pick(withRuns(d, 'moveTo'))) },
  'new paragraph not marked as new': { must: true, on: 'tracked', do: (d) => drop(pick(deep(d, 'ins').filter((e) => isW(e.parentNode, 'rPr') && !up(e, 'tc') && /\w{4}/.test(e.parentNode!.parentNode!.parentNode!.textContent ?? '')))) },
  // Only where a reader would see it: the paragraph has a printed number, at a level written differently from the next, or with no numbered style behind it.
  'clause number level altered': { must: true, on: 'both', do: (d, f) => { const l = pick(numbered(d).filter((n) => { const x = levels(f, n); return !!x[0] && !!x[1] && x[0] !== x[1]; }).flatMap((n) => kids(n, 'ilvl')).filter((x) => /^[01]$/.test(x.getAttributeNS(W, 'val') ?? ''))); if (!l) return false; l.setAttributeNS(W, 'w:val', l.getAttributeNS(W, 'val') === '0' ? '1' : '0'); return true; } },
  'clause number removed': { must: true, on: 'both', do: (d, f) => drop(pick(numbered(d).filter((n) => !!levels(f, n)[Number(kids(n, 'ilvl')[0]?.getAttributeNS(W, 'val') ?? 0)] && kids(n.parentNode!, 'pStyle').length === 0))) },
  'bold lost from unchanged text': { must: true, on: 'both', do: (d) => { const b = pick(deep(d, 'b').filter((x) => isW(x.parentNode, 'rPr') && isW(x.parentNode!.parentNode, 'r') && /\w/.test(x.parentNode!.parentNode!.textContent ?? '') && !x.getAttributeNS(W, 'val') && !up(x, ...CHANGED, 'rPrChange'))); return drop(b); } },
  'underline added to unchanged text': { must: true, on: 'tracked', do: (d) => setLook(d, plain(d, /\w{4}/), 'u', { val: 'single' }) },
  'words hidden': { must: true, on: 'both', do: (d) => setLook(d, plain(d, /\w{6}/), 'vanish', {}) },
  'link sent somewhere else': { must: true, on: 'both', do: (_, f) => { const n = 'word/_rels/document.xml.rels'; const x = decoder.decode(f.get(n) ?? new Uint8Array()); const used = decoder.decode(f.get('word/document.xml') ?? new Uint8Array()); const m = [...x.matchAll(/<Relationship\b[^>]*\/hyperlink"[^>]*>/g)].map((k) => k[0]).find((k) => used.includes(`"${/\bId="([^"]+)"/.exec(k)?.[1]}"`)); if (!m) return false; f.set(n, encoder.encode(x.replace(m, m.replace(/Target="[^"]*"/, 'Target="https://example.com/elsewhere"')))); return true; } },
  'cross-reference sent to another clause': { must: true, on: 'both', do: (d) => swap(pick(deep(d, 'instrText').filter((t) => /_Ref\d+/.test(t.textContent ?? ''))), /_Ref\d+/, '_Ref999999999') },
  'picture removed': { must: true, on: 'both', do: (d) => drop(pick(deep(d, 'drawing').filter((x) => deep(x, 'txbxContent').length === 0))) },
  'picture file swapped for another': { must: true, on: 'both', do: (_, f) => { const n = [...f.keys()].filter((k) => /word\/media\/.*\.(png|jpe?g|emf|wmf)$/i.test(k)); if (!n.length) return false; const b = f.get(n[0]!)!.slice(); b[b.length - 30] = b[b.length - 30]! ^ 0xff; f.set(n[0]!, b); return true; } },
  'file cut short (not valid)': { must: true, on: 'both', do: (_, f) => { const n = 'word/document.xml'; const b = f.get(n); if (!b) return false; f.set(n, b.slice(0, b.length - 40)); return true; } },
  // PLAN.md promises the words after "Reject all", not their formatting.
  'tracked formatting record removed': { must: false, on: 'tracked', do: (d) => drop(pick(deep(d, 'rPrChange').filter((x) => isW(x.parentNode?.parentNode, 'r')))) },
  // static redline only
  'insertion printed in black': { must: true, on: 'static', do: (d) => { const c = pick(coloured(d, BLUE)); if (!c) return false; const box = c.parentNode as El; drop(kids(box, 'u')[0]); return drop(c); } },
  'deletion printed without its strike': { must: true, on: 'static', do: (d) => drop(pick(coloured(d, RED).flatMap((c) => kids(c.parentNode!, 'strike')))) },
  'cover page count altered': { must: true, on: 'static', do: (d) => { const p = deep(d, 'p').slice(0, 40).find((x) => /insertions?/i.test(x.textContent ?? '') && /\d/.test(x.textContent ?? '')); const t = p && deep(p, 't').find((x) => /\d/.test(x.textContent ?? '')); return swap(t, /\d/, digit); } },
  'tracked change left inside': { must: true, on: 'static', do: (d) => { const r = pick(deep(d, 'r').filter((x) => isW(x.parentNode, 'p') && deep(x, 't').length > 0)); if (!r) return false; const w = d.createElementNS(W, 'w:ins'); w.setAttributeNS(W, 'w:id', '99999'); w.setAttributeNS(W, 'w:author', 'x'); r.parentNode!.insertBefore(w, r); w.appendChild(r); return true; } },
  // where the promise ends
  'type size altered': { must: false, on: 'both', do: (d) => setLook(d, plain(d, /\w{6}/), 'sz', { val: '8' }) },
  'words turned white': { must: false, on: 'both', do: (d) => setLook(d, plain(d, /\w{6}/), 'color', { val: 'FFFFFF' }) },
  'words struck through though unchanged': { must: false, on: 'tracked', do: (d) => setLook(d, plain(d, /\w{6}/), 'strike', {}) },
  'superscript added (10 to the 6th for 106)': { must: false, on: 'both', do: (d) => setLook(d, plain(d, /\d/), 'vertAlign', { val: 'superscript' }) },
  'alignment altered': { must: false, on: 'both', do: (d) => { const j = pick(deep(d, 'jc').filter((x) => isW(x.parentNode, 'pPr') && !up(x, 'pPrChange'))); if (!j) return false; j.setAttributeNS(W, 'w:val', j.getAttributeNS(W, 'val') === 'right' ? 'left' : 'right'); return true; } },
  'indent altered': { must: false, on: 'both', do: (d) => { const j = pick(deep(d, 'ind').filter((x) => isW(x.parentNode, 'pPr') && !up(x, 'pPrChange'))); if (!j) return false; j.setAttributeNS(W, 'w:left', '4000'); return true; } },
  'page margins altered': { must: false, on: 'both', do: (d) => { const m = deep(d, 'pgMar').filter((x) => !up(x, 'sectPrChange')).pop(); if (!m) return false; m.setAttributeNS(W, 'w:left', '3333'); return true; } },
  'tracked paragraph-setting record removed': { must: false, on: 'tracked', do: (d) => drop(pick(deep(d, 'pPrChange'))) },
  'table cell span altered': { must: false, on: 'both', do: (d) => { const g = pick(deep(d, 'gridSpan')); if (!g) return false; g.setAttributeNS(W, 'w:val', String(Number(g.getAttributeNS(W, 'val')) + 1)); return true; } },
  'elements in an order Word\'s rules forbid': { must: false, on: 'both', do: (d) => { const p = pick(deep(d, 'pPr').filter((x) => kids(x, 'pStyle').length > 0 && kids(x, 'jc').length > 0 && isW(x.parentNode, 'p'))); if (!p) return false; p.appendChild(kids(p, 'pStyle')[0]!); return true; } },
};

const done = new Set(existsSync(results!) ? readFileSync(results!, 'utf8').split('\n').filter(Boolean).map((l) => { const r = JSON.parse(l) as { id: string; kind: string; damage: string }; return `${r.id}|${r.kind}|${r.damage}`; }) : []);
const usable = readdirSync(folder!).filter((d) => /^(plain|versions|everything)-/.test(d) && existsSync(join(folder!, d, 'rust-static.docx')) && statSync(join(folder!, d, 'original.docx')).size < 160_000).sort();
let used = 0;
for (const [i, id] of usable.entries()) {
  if (i % Number(shards) !== Number(shard)) continue;
  if (used >= Number(limit)) break;
  const load = (n: string): Uint8Array => new Uint8Array(readFileSync(join(folder!, id, n)));
  const original = load('original.docx'), modified = load('modified.docx');
  const uploads = createUploadCache(original, modified);
  let counted = false;
  for (const kind of ['tracked', 'static'] as const) {
    const genuine = load(`rust-${kind}.docx`);
    const check = async (output: Uint8Array) => kind === 'tracked' ? checkTrackedChanges({ original, modified, output, uploads }) : checkStaticRedline({ original, modified, output, uploads, ...COVER });
    if (!(await check(genuine)).passed) continue; // only sound redlines can be spoiled
    if (!counted) { used++; counted = true; }
    for (const [damage, rule] of Object.entries(DAMAGE)) {
      if (rule.on !== 'both' && rule.on !== kind) continue;
      if (done.has(`${id}|${kind}|${damage}`)) continue;
      state = [...`${id}${kind}${damage}`].reduce((h, c) => (Math.imul(h, 31) + c.charCodeAt(0)) & 0x7fffffff, 11);
      const files = await unzip(genuine);
      const main = [...files.keys()].find((n) => /^word\/document\d*\.xml$/.test(n))!;
      const before = files.get(main)!;
      const d = new DOMParser().parseFromString(decoder.decode(before), 'application/xml') as unknown as Document;
      if (!rule.do(d, files)) continue;
      if (files.get(main) === before) files.set(main, encoder.encode(new XMLSerializer().serializeToString(d as never)));
      let caught = false, by: string[] = [];
      try { const r = await check(await zip(files)); caught = !r.passed; by = r.checks.filter((c) => !c.passed).map((c) => c.id); } catch (e) { caught = true; by = [`stopped: ${String(e).slice(0, 80)}`]; }
      appendFileSync(results!, JSON.stringify({ id, kind, damage, must: rule.must, caught, by }) + '\n');
    }
  }
}
console.log(`shard ${shard}: ${used} contracts`);
