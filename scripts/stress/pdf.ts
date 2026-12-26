/**
 * Stress test tooling: the PDF step on real contracts. For each static redline the Checker has passed:
 *   1. it is converted by the real converter container, and the PDF is checked, as on the page;
 *   2. the changed-pages PDF is cut from it and checked;
 *   3. (every contract in the `spoil` share) spoiled PDFs are put to the same checks: a PDF made from a redline that has
 *      lost or altered something, a PDF with pages taken out or exchanged, a changed-pages PDF with a changed page left out.
 *
 * Usage: npx tsx scripts/stress/pdf.ts <ids.txt> <pair folder> <results.jsonl> <shard> <shards> [spoil every nth=3] [converter address]
 */
import { appendFileSync, existsSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { PDFDocument } from 'pdf-lib';
import { checkChangedPages, checkPdfComplete, type CheckReport } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { makeChangedPagesPdf } from '../../src/producer/changed-pages';
import { makePrintCopy } from '../../src/producer/print-copy';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
type El = Element;
const [idsPath, folder, results, shard = '0', shards = '1', nth = '3', address = 'http://127.0.0.1:8099'] = process.argv.slice(2);
if (!idsPath || !folder || !results) throw new Error('usage: pdf.ts <ids.txt> <folder> <results.jsonl> <shard> <shards> [nth] [address]');

let state = 1;
const random = (): number => { state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff; return state / 0x7fffffff; };
const pick = <T,>(items: T[]): T | undefined => items[Math.floor(random() * items.length)];
const deep = (e: El | Document, name: string): El[] => { const l = e.getElementsByTagNameNS(W, name); return Array.from({ length: l.length }, (_, i) => l.item(i) as El); };
const say = (t: El | undefined, like: RegExp, into: string | ((m: string) => string)): boolean => {
  if (!t) return false;
  const before = t.textContent ?? '', after = before.replace(like, into as never);
  if (after === before) return false;
  while (t.firstChild) t.removeChild(t.firstChild);
  t.appendChild(t.ownerDocument!.createTextNode(after)); t.setAttribute('xml:space', 'preserve');
  return true;
};
/** Text pieces of the redline after its cover page. (A few in a contract stand in a hidden place, or twice in the file for one place on the page: a word lost there is a word the PDF never prints, so a miss here is not always the check's.) */
const body = (d: Document): El[] => deep(d, 't').slice(60).filter((t) => (t.textContent ?? '').trim().length > 0);
const colourOf = (t: El): string => { const c = deep(t.parentNode as El, 'color')[0]; return (c?.getAttributeNS(W, 'val') ?? '').toUpperCase(); };
const INSERTED = '0000FF';
const blacken = (t: El | undefined): boolean => { const c = t && deep(t.parentNode as El, 'color')[0]; if (!c) return false; c.setAttributeNS(W, 'w:val', '000000'); return true; };

/** Text pieces after the cover page (which ends with the first section break). */
const afterCover = (d: Document): El[] => { const all = deep(d, 't'); const end = deep(d, 'sectPr')[0]; return end ? all.filter((t) => (end.compareDocumentPosition(t) & 4) !== 0) : all; };
/** Repeat `count` neighbouring words of the document, at a random place, inside a piece of text. */
const repeatWords = (count: number) => (d: Document): boolean => {
  const words = afterCover(d).map((t) => t.textContent ?? '').join(' ').split(/\s+/).filter((w) => /[a-z]{2}/i.test(w));
  const from = Math.floor(random() * Math.max(1, words.length - count));
  return words.length > count && say(pick(body(d).filter((t) => /\w \w/.test(t.textContent ?? ''))), /(\w) (\w)/, `$1 ${words.slice(from, from + count).join(' ')} $2`);
};
/**
 * A PDF that lacks something the redline has. Rather than spoil the PDF, the redline it is checked against is given
 * that something extra: to the check the two are the same, and no second conversion is needed.
 */
const LACKING: Record<string, (d: Document) => boolean> = {
  'lacks the word "not"': (d) => say(pick(body(d).filter((t) => /\b(shall|may|will|is) /.test(t.textContent ?? ''))), /\b(shall|may|will|is) /, '$1 not '),
  'lacks 1 word': repeatWords(1), 'lacks 5 words': repeatWords(5), 'lacks 20 words': repeatWords(20), 'lacks 50 words': repeatWords(50), 'lacks 100 words': repeatWords(100), 'lacks 300 words': repeatWords(300),
  'shows another figure (one digit)': (d) => say(pick(body(d).filter((t) => /\d/.test(t.textContent ?? ''))), /\d/, (m) => String((Number(m) + 1) % 10)),
};
/** Damage to the colours, which does need the spoiled redline to be converted. */
const COLOURS: Record<string, (d: Document) => boolean> = {
  'one insertion printed in black': (d) => blacken(pick(body(d).filter((x) => colourOf(x) === INSERTED))),
  'every insertion of the main text printed in black': (d) => afterCover(d).filter((x) => colourOf(x) === INSERTED).map(blacken).some(Boolean),
};

/** As on the page: the converter is given a copy prepared for it, and the result is compared with the redline itself. */
async function convert(redline: Uint8Array): Promise<{ status: number; pdf?: Uint8Array; seconds: number; message?: string }> {
  const docx = await makePrintCopy(redline);
  const began = Date.now();
  for (let attempt = 0; ; attempt++) {
    const reply = await fetch(`${address}/convert`, { method: 'POST', headers: { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }, body: new Blob([docx.slice().buffer]) });
    if (reply.status === 503 && attempt < 20) { await reply.arrayBuffer(); await new Promise((r) => setTimeout(r, 1500)); continue; }
    const seconds = (Date.now() - began) / 1000;
    return reply.ok ? { status: reply.status, pdf: new Uint8Array(await reply.arrayBuffer()), seconds } : { status: reply.status, seconds, message: (await reply.text()).slice(0, 200) };
  }
}
const failed = (r: CheckReport): unknown[] => r.checks.filter((c) => !c.passed).map((c) => ({ id: c.id, message: c.failure?.message, where: c.failure?.where, expected: String(c.failure?.expected ?? '').slice(0, 160), found: String(c.failure?.found ?? '').slice(0, 160) }));
async function pages(pdf: Uint8Array, order: (n: number) => number[]): Promise<Uint8Array> {
  const from = await PDFDocument.load(pdf, { updateMetadata: false }), to = await PDFDocument.create();
  for (const page of await to.copyPages(from, order(from.getPageCount()))) to.addPage(page);
  return to.save();
}
const upTo = (n: number): number[] => Array.from({ length: n }, (_, i) => i);

const done = new Set(existsSync(results) ? readFileSync(results, 'utf8').split('\n').filter(Boolean).map((l) => (JSON.parse(l) as { id: string }).id) : []);
const ids = readFileSync(idsPath, 'utf8').split('\n').filter(Boolean).filter((_, i) => i % Number(shards) === Number(shard));
for (const [at, id] of ids.entries()) {
  if (done.has(id)) continue;
  state = [...id].reduce((h, c) => (Math.imul(h, 31) + c.charCodeAt(0)) >>> 0, 7) & 0x7fffffff;
  const row: Record<string, unknown> = { id };
  try {
    const staticRedline = new Uint8Array(readFileSync(join(folder, id, 'rust-static.docx')));
    const made = await convert(staticRedline);
    Object.assign(row, { status: made.status, seconds: made.seconds, message: made.message });
    if (made.pdf) {
      const pdf = made.pdf;
      writeFileSync(join(folder, id, 'redline.pdf'), pdf);
      let began = Date.now();
      const report = await checkPdfComplete({ staticRedline, pdf });
      Object.assign(row, { complete: report.passed, completeFailures: failed(report), note: report.checks[0]?.note, checkSeconds: (Date.now() - began) / 1000 });
      began = Date.now();
      const spoiled: Record<string, boolean | string> = {};
      try {
        const cut = await makeChangedPagesPdf(pdf, staticRedline);
        const cutReport = await checkChangedPages({ staticRedline, pdf, changedPages: cut.pdf });
        Object.assign(row, { changedPages: cutReport.passed, changedPagesFailures: failed(cutReport), kept: cut.kept.length, total: cut.total, cutSeconds: (Date.now() - began) / 1000 });
        writeFileSync(join(folder, id, 'changed-pages.pdf'), cut.pdf);
        if (at % Number(nth) === 0 && cutReport.passed && cut.kept.length > 2) {
          const out = 1 + Math.floor(random() * (cut.kept.length - 1));
          const noted = async (what: string, file: Uint8Array): Promise<void> => { spoiled[what] = !(await checkChangedPages({ staticRedline, pdf, changedPages: file })).passed; };
          await noted('changed pages: one changed page left out', await pages(cut.pdf, (n) => upTo(n).filter((i) => i !== out)));
          await noted('changed pages: last changed page left out', await pages(cut.pdf, (n) => upTo(n - 1)));
          await noted('changed pages: two pages exchanged', await pages(cut.pdf, (n) => [0, 2, 1, ...upTo(n).slice(3)]));
          await noted('changed pages: one page twice', await pages(cut.pdf, (n) => [...upTo(n), n - 1]));
        }
      } catch (error) { row.cutError = String(error).slice(0, 200); }
      if (at % Number(nth) === 0 && report.passed) {
        const files = await unzip(staticRedline);
        const main = 'word/document.xml';
        for (const [what, spoil] of Object.entries({ ...LACKING, ...COLOURS })) {
          const d = new DOMParser().parseFromString(new TextDecoder().decode(files.get(main)!), 'application/xml') as unknown as Document;
          if (!spoil(d)) continue;
          const worse = new Map(files); worse.set(main, new TextEncoder().encode(new XMLSerializer().serializeToString(d as never)));
          if (what in LACKING) { spoiled[what] = !(await checkPdfComplete({ staticRedline: await zip(worse), pdf })).passed; continue; }
          const reply = await convert(await zip(worse));
          spoiled[what] = reply.pdf ? !(await checkPdfComplete({ staticRedline, pdf: reply.pdf })).passed : `not converted (${reply.status})`;
        }
        const n = (await PDFDocument.load(pdf, { updateMetadata: false })).getPageCount();
        if (n > 4) {
          const out = 2 + Math.floor(random() * (n - 3));
          spoiled['a page missing'] = !(await checkPdfComplete({ staticRedline, pdf: await pages(pdf, (k) => upTo(k).filter((i) => i !== out)) })).passed;
          spoiled['two pages exchanged'] = !(await checkPdfComplete({ staticRedline, pdf: await pages(pdf, (k) => upTo(k).map((i) => (i === out ? out + 1 : i === out + 1 ? out : i))) })).passed;
        }
      }
      if (Object.keys(spoiled).length) row.spoiled = spoiled;
    }
  } catch (error) { row.error = String(error instanceof Error ? error.stack ?? error.message : error).slice(0, 400); }
  appendFileSync(results, JSON.stringify(row) + '\n');
}
