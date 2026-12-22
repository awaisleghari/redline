import { execFileSync } from 'node:child_process';
import { initialize } from 'docxodus/core';
import { rgb } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkChangedPages, checkPdfComplete, CHECKS_FOR } from '../../src/checker';
import { readPdf } from '../../src/checker/pdf';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { makeChangedPagesPdf, pageList } from '../../src/producer/changed-pages';
import { produceTrackedChanges } from '../../src/producer/produce';
import { extractOf, lineFor, pageObjectsIn } from '../fixtures/changed-pages';
import { PDF_DOCUMENT_PAIRS } from '../fixtures/pdf-documents';
import { buildLargeContract } from '../fixtures/large';
import { ALL_PAIR_SPECS, buildDocx, buildPair, pairById } from '../fixtures/pairs';
import { containerLog, containerOfficeProcesses, containerScratchFiles, convertToPdf, DOCX_TYPE, removeContainer, startExtraContainer } from './container';
import { staticRedline, convertedPairs } from './redline-fixtures';

beforeAll(async () => {
  await initialize();
});

describe('the changed-pages PDF, cut from OnlyOffice PDFs', () => {
  // A contract of some twelve pages with three changes: near the start, in the middle and at the very end.
  const clause = (n: number, days = 'thirty'): string => `Clause ${n}. The Supplier shall deliver the services described in schedule ${n} within ${days} Business Days of the request, and the Customer shall pay for them within ${days} days of the invoice for schedule ${n}.`;
  const contract = (changed: number[]) => buildDocx({ blocks: Array.from({ length: 300 }, (_, i) => ({ kind: 'p' as const, text: clause(i + 1, changed.includes(i + 1) ? 'sixty' : 'thirty') })) });
  /** The pages after the cover on which some text is printed in the colour of an insertion, a deletion or a move: found here from the text, not from the lines. */
  const pagesWithChangedText = async (pdf: Uint8Array): Promise<number[]> => [...new Set((await readPdf(pdf)).chars.filter((char) => char.page > 1 && ['0000FF', 'FF0000', '008000'].includes(char.color)).map((char) => char.page))].sort((a, b) => a - b);

  it('three changes in a long contract give the cover page and the three pages they are on; a changed page left out, or a page altered, is refused', async () => {
    const redline = await staticRedline(await contract([]), await contract([4, 150, 300]));
    const pdf = await convertToPdf(redline);
    const made = await makeChangedPagesPdf(pdf, redline);
    const changed = await pagesWithChangedText(pdf);
    expect(changed.length).toBe(3);
    expect(made.total).toBeGreaterThan(10);
    expect(made.kept).toEqual([1, ...changed]);
    expect(changed[0]).toBe(2);
    expect(changed[2]).toBe(made.total);
    expect(await pageObjectsIn(made.pdf)).toBe(4);
    // Each kept page holds its changed clause, whole and in the PDF's own words; the pages between are not there.
    const cut = await readPdf(made.pdf);
    const text = (page: number): string => cut.chars.filter((char) => char.page === page).map((char) => char.c).join('');
    expect(cut.pages).toBe(4);
    expect(text(1)).toContain(`Changedpagesonly:thisfileholdspages${pageList(made.kept).replace(/ /g, '')}ofthe${made.total}pagesofthefullredline.`);
    expect(text(2)).toContain('Clause4.');
    expect(text(3)).toContain('Clause150.');
    expect(text(4)).toContain('Clause300.');
    expect(made.pdf.length).toBeLessThan(pdf.length);
    const report = await checkChangedPages({ staticRedline: redline, pdf, changedPages: made.pdf });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
    expect(report.passed).toBe(true);
    expect(report.checks[0]!.note).toBe(`Holds pages ${pageList(made.kept)} of the PDF's ${made.total}: the cover page and all 3 pages on which a change is marked.`);

    // The page with the middle change left out, by hand, with a first page that says truly what the file holds.
    const without = [1, changed[0]!, changed[2]!];
    const lacking = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, without, { text: lineFor(pageList(without), made.total), y: 300 }) });
    expect(lacking.passed).toBe(false);
    expect(lacking.checks.filter((c) => !c.passed).map((c) => c.id)).toEqual(['changed-pages-kept']);
    expect(lacking.checks[0]!.failure?.message).toBe(`Page ${changed[1]} of the PDF holds a marked change and is not in the changed-pages PDF.`);
    // An unchanged page in its place.
    const swapped = [1, changed[0]!, changed[1]! + 1, changed[2]!];
    const wrongPage = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, swapped, { text: lineFor(pageList(swapped), made.total), y: 300 }) });
    expect(wrongPage.checks.filter((c) => !c.passed).map((c) => c.id)).toEqual(['changed-pages-kept']);
    // The genuine file with one word painted out.
    const altered = await extractOf(pdf, made.kept, { text: lineFor(pageList(made.kept), made.total), y: 300 }, (doc) => doc.getPage(2).drawRectangle({ x: 60, y: 400, width: 200, height: 14, color: rgb(1, 1, 1) }));
    const alteredReport = await checkChangedPages({ staticRedline: redline, pdf, changedPages: altered });
    expect(alteredReport.checks.filter((c) => !c.passed).map((c) => c.id)).toEqual(CHECKS_FOR['changed-pages-pdf']);
    expect(alteredReport.checks[1]!.failure?.message).toMatch(/is not a page of the PDF/);
  }, 120_000);

  it('a header and a footer that change on every page keep the first page; the change in the text keeps its own', async () => {
    const withFurniture = async (changed: number[], draft: number, year: number): Promise<Uint8Array> =>
      buildDocx({ blocks: Array.from({ length: 300 }, (_, i) => ({ kind: 'p' as const, text: clause(i + 1, changed.includes(i + 1) ? 'sixty' : 'thirty') })), header: `Draft ${draft} - Confidential`, footer: `Alpha Holdings Limited ${year}` });
    const redline = await staticRedline(await withFurniture([], 1, 2025), await withFurniture([150], 2, 2026));
    const pdf = await convertToPdf(redline);
    const reading = await readPdf(pdf);
    // Every page after the cover prints the changed header and footer: text in the colours of a change on each.
    expect(await pagesWithChangedText(pdf)).toEqual(Array.from({ length: reading.pages - 1 }, (_, i) => i + 2));
    // (The margins are 72 points: the header's line stands above them, the footer's below, the text between.)
    const inText = [...new Set(reading.chars.filter((char) => char.page > 1 && char.color !== '000000' && char.y > 72 && char.y < 770).map((char) => char.page))];
    expect(inText.length).toBeGreaterThanOrEqual(1);
    expect(inText[0]).toBeGreaterThan(3);
    const made = await makeChangedPagesPdf(pdf, redline);
    expect(made.kept).toEqual([1, 2, ...inText]);
    const cut = await readPdf(made.pdf);
    expect(cut.chars.filter((char) => char.page === 1).map((char) => char.c).join('')).toContain(`ofthe${made.total}pagesofthefullredline.Achangeinaheaderorfooterisshownonthefirstpageitappearson,notoneverypage.`);
    const report = await checkChangedPages({ staticRedline: redline, pdf, changedPages: made.pdf });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
    expect(report.checks[0]!.note).toContain(`${made.total - made.kept.length} more pages repeat such a change and need not be kept.`);
    // Without the Word file to say where the margins are, every page is kept; and that file passes as well.
    const all = await makeChangedPagesPdf(pdf);
    expect(all.kept.length).toBe(made.total);
    expect((await checkChangedPages({ staticRedline: redline, pdf, changedPages: all.pdf })).passed).toBe(true);
    // By hand: the first page of the header's change left out for a later one; and the right pages with a first page that does not say pages were left out.
    const later = [1, 3, ...inText];
    const wrong = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, later, { text: lineFor(pageList(later), made.total), secondLine: 'A change in a header or footer is shown on the first page it appears on, not on every page.', y: 300 }) });
    expect(wrong.checks.filter((c) => !c.passed).map((c) => c.id)).toEqual(['changed-pages-kept']);
    expect(wrong.checks[0]!.failure?.message).toMatch(/^Page 2 of the PDF holds a marked change and is not in the changed-pages PDF/);
    const silent = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, made.kept, { text: lineFor(pageList(made.kept), made.total), y: 300 }) });
    expect(silent.checks[1]!.failure?.message).toMatch(/^What the first page of the changed-pages PDF says it holds is not what it holds/);
  }, 180_000);

  it('a clause divided in two and two joined, with no word changed: each note is printed and its page is a changed page', async () => {
    // Clause 100 becomes two paragraphs and clauses 200 and 201 become one; every word stays as it was.
    const [first, second] = [`${clause(100).split(', and ')[0]!}, `, `and ${clause(100).split(', and ')[1]!}`];
    const blocks = (after: boolean) =>
      Array.from({ length: 300 }, (_, i) => i + 1).flatMap((n) => {
        if (n === 100 && after) return [first, second];
        if (n === 200 && after) return [`${clause(200)} ${clause(201)}`];
        if (n === 201 && after) return [];
        return [n === 200 ? `${clause(200)} ` : clause(n)];
      }).map((text) => ({ kind: 'p' as const, text }));
    const redline = await staticRedline(await buildDocx({ blocks: blocks(false) }), await buildDocx({ blocks: blocks(true) }));
    const xml = new TextDecoder().decode((await unzip(redline)).get('word/document.xml')!);
    expect(xml.match(/<w:rStyle w:val="RedlineParagraphSign"\/>/g)).toHaveLength(2);
    const pdf = await convertToPdf(redline);
    const reading = await readPdf(pdf);
    // The two notes are printed in full, each after its clause, in black: nothing of them is in the colour of a change.
    const signs = reading.chars.filter((char) => char.c === '¶' && char.page > 1);
    expect(signs.map((char) => char.color)).toEqual(['000000', '000000']);
    const printed = reading.chars.filter((char) => char.page > 1).map((char) => char.c).join('').replace(/\s+/g, '');
    expect(printed).toContain('¶breakadded');
    expect(printed).toContain('¶breakremoved');
    expect(reading.chars.filter((char) => char.page > 1 && ['0000FF', 'FF0000', '008000'].includes(char.color))).toEqual([]);
    const pageOf = (words: string): number => {
      const pages = Array.from({ length: reading.pages }, (_, i) => i + 1).filter((n) => reading.chars.filter((char) => char.page === n).map((char) => char.c).join('').includes(words));
      expect(pages.length).toBeGreaterThanOrEqual(1);
      return pages[0]!;
    };
    expect([pageOf('Clause100.'), pageOf('Clause200.')]).toContain(signs[0]!.page);
    // The PDF check counts their letters and signs: the PDF passes, and a PDF of the same redline without its notes does not.
    const complete = await checkPdfComplete({ staticRedline: redline, pdf });
    expect(complete.checks.filter((c) => !c.passed)).toEqual([]);
    const files = await unzip(redline);
    files.set('word/document.xml', new TextEncoder().encode(xml.replace(/<w:r><w:rPr><w:rStyle w:val="RedlineParagraphSign"\/>(?:(?!<\/w:r>).)*<\/w:r>/g, '')));
    const lacking = await checkPdfComplete({ staticRedline: redline, pdf: await convertToPdf(await zip(files)) });
    expect(lacking.passed).toBe(false);
    // (The two notes hold 24 letters and signs between them: exactly those are missed.)
    expect(lacking.checks.find((c) => !c.passed)!.failure!.found).toMatch(/^24 fewer: /);
    // Changed pages: the cover page and the pages of the two notes, and nothing else is marked in the whole document.
    const made = await makeChangedPagesPdf(pdf, redline);
    expect(made.kept).toEqual([1, ...new Set(signs.map((char) => char.page))]);
    expect(made.kept.length).toBe(3);
    const report = await checkChangedPages({ staticRedline: redline, pdf, changedPages: made.pdf });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
    // By hand: the page of the first sign left out is a changed page left out.
    const without = [1, made.kept[2]!];
    const dropped = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, without, { text: lineFor(pageList(without), made.total), y: 300 }) });
    expect(dropped.checks.filter((c) => !c.passed).map((c) => c.id)).toEqual(['changed-pages-kept']);
  }, 180_000);

  it('for every generated pair, every PDF test document and the 100-page contract, the file is cut and the Checker passes it', async () => {
    const documents = [
      ...(await Promise.all(ALL_PAIR_SPECS.map(async (spec) => ({ id: spec.id, ...(await buildPair(spec)) })))),
      ...(await Promise.all(PDF_DOCUMENT_PAIRS.map(async (spec) => ({ id: spec.id, ...(await spec.build()) })))),
      { id: 'the 100-page contract', ...(await buildLargeContract()) },
    ];
    const failures: string[] = [];
    let cutShorter = 0;
    for await (const { pair, redline, pdf } of convertedPairs(documents)) {
      const made = await makeChangedPagesPdf(pdf, redline);
      const report = await checkChangedPages({ staticRedline: redline, pdf, changedPages: made.pdf });
      for (const check of report.checks) if (!check.passed) failures.push(`${pair.id}: ${check.id}: ${check.failure?.message}`);
      // Every page that prints text in the colour of a change is among the pages kept, unless all of that text was
      // printed at the same place on a page before it that is kept (a header's or footer's change, shown once).
      const coloured = (await readPdf(pdf)).chars.filter((char) => char.page > 1 && ['0000FF', 'FF0000', '008000'].includes(char.color));
      const at = (char: (typeof coloured)[number]): string => `${char.c} ${char.color} ${char.x.toFixed(1)} ${char.y.toFixed(1)}`;
      const missing = (await pagesWithChangedText(pdf)).filter((page) => {
        if (made.kept.includes(page)) return false;
        const before = new Set(coloured.filter((char) => char.page < page && made.kept.includes(char.page)).map(at));
        return !coloured.filter((char) => char.page === page).every((char) => before.has(at(char)));
      });
      if (missing.length > 0) failures.push(`${pair.id}: page ${missing.join(', ')} prints changed text and was not kept`);
      if (made.kept.length < made.total) cutShorter++;
    }
    expect(failures).toEqual([]);
    expect(cutShorter).toBeGreaterThan(0);
  }, 600_000);
});

describe("OnlyOffice's converter cannot be made to print a file from the server", () => {
  // Found by the independent review of 2 December 2026: OnlyOffice's converter reads whatever a document's
  // relationships point at. The server removes every relationship that leads outside the document first.
  const name = 'redline-pdf-onlyoffice-inside-test';
  const url = 'http://127.0.0.1:8796';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const X2T = '/var/www/onlyoffice/documentserver/server/FileConverter/bin/x2t';
  const printedText = async (pdf: Uint8Array): Promise<string> => (await readPdf(pdf)).chars.map((char) => char.c).join('');

  /** A redline that asks for a file of the server's to be brought into its text. */
  async function crafted(relationship: string): Promise<Uint8Array> {
    const pair = await buildPair(pairById('one-word-change'));
    const files = await unzip(await staticRedline(pair.original, pair.modified));
    const decoder = new TextDecoder();
    const rels = decoder.decode(files.get('word/_rels/document.xml.rels')!).replace('</Relationships>', `${relationship}</Relationships>`);
    const document = decoder.decode(files.get('word/document.xml')!).replace(/<w:body>/, `<w:body><w:altChunk xmlns:r="${R}" r:id="rIdOutside"/>`);
    files.set('word/_rels/document.xml.rels', new TextEncoder().encode(rels));
    files.set('word/document.xml', new TextEncoder().encode(document));
    return zip(files);
  }

  it('an imported chunk that names a file on the server, six ways: printed by the converter left to itself, never through the server', async () => {
    startExtraContainer(name, 8796, {});
    try {
      for (let attempt = 0; attempt < 60; attempt++) {
        try {
          if ((await fetch(`${url}/health`)).ok) break;
        } catch {
          await new Promise((resolve) => setTimeout(resolve, 250));
        }
      }
      // (The converter's own folder for scratch files is the only place a test can put a file: the rest is read-only.)
      execFileSync('docker', ['exec', name, 'sh', '-c', "printf 'SERVERFILE7Q confidential line' > /tmp/victim.txt"]);
      const attacks: Record<string, { relationship: string; utf16?: boolean }> = {
        'external, by path': { relationship: `<Relationship Id="rIdOutside" Type="${R}/aFChunk" Target="/tmp/victim.txt" TargetMode="External"/>` },
        'internal, by path': { relationship: `<Relationship Id="rIdOutside" Type="${R}/aFChunk" Target="/tmp/victim.txt"/>` },
        'internal, climbing out of the package': { relationship: `<Relationship Id="rIdOutside" Type="${R}/aFChunk" Target="../../../../../../../tmp/victim.txt"/>` },
        'dressed as a picture': { relationship: `<Relationship Id="rIdOutside" Type="${R}/image" Target="/tmp/victim.txt" TargetMode="External"/>` },
        'numeric entity disguised aFChunk': { relationship: `<Relationship Id="rIdOutside" Type="${R}/&#x61;FChunk" Target="&#47;tmp&#47;victim.txt" TargetMode="&#69;xternal"/>` },
        'UTF-16LE encoded .rels': { relationship: `<Relationship Id="rIdOutside" Type="${R}/aFChunk" Target="/tmp/victim.txt" TargetMode="External"/>`, utf16: true },
      };
      const leakedAlone: string[] = [];
      for (const [how, spec] of Object.entries(attacks)) {
        let docx = await crafted(spec.relationship);
        if (spec.utf16) {
          const files = await unzip(docx);
          const relsText = new TextDecoder().decode(files.get('word/_rels/document.xml.rels')!).replace(/encoding="[^"]*"/i, 'encoding="UTF-16"');
          files.set('word/_rels/document.xml.rels', new Uint8Array(Buffer.from(`\ufeff${relsText}`, 'utf16le')));
          docx = await zip(files);
        }
        // The converter run by hand, without the server in front of it: raw x2t must really leak on the main forms, or this test proves nothing.
        const alone = execFileSync('docker', ['exec', '-i', name, 'sh', '-c', `mkdir /tmp/alone && cd /tmp/alone && cat > in.docx && ${X2T} /tmp/alone/in.docx /tmp/alone/out.pdf >/dev/null 2>&1; cat out.pdf; cd / && rm -rf /tmp/alone`], { input: docx, maxBuffer: 64 * 1024 * 1024 });
        if ((await printedText(new Uint8Array(alone))).includes('SERVERFILE7Q')) leakedAlone.push(how);
        // Through the server: converted, and nothing of the file is printed.
        const reply = await fetch(`${url}/convert`, { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([docx.slice().buffer]) });
        expect(reply.status, how).toBe(200);
        const text = await printedText(new Uint8Array(await reply.arrayBuffer()));
        expect(text, how).not.toContain('SERVERFILE7Q');
        expect(text, how).toContain('ThisServicesAgreementismadebetween');
      }
      expect(leakedAlone).toEqual(expect.arrayContaining(['external, by path', 'numeric entity disguised aFChunk', 'UTF-16LE encoded .rels']));
      // A linked web address is no way in either, and an ordinary hyperlink is still converted.
      const link = await crafted(`<Relationship Id="rIdOutside" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/>`);
      expect((await fetch(`${url}/convert`, { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([link.slice().buffer]) })).status).toBe(200);
      execFileSync('docker', ['exec', name, 'rm', '/tmp/victim.txt']);
      expect(containerScratchFiles(name)).toEqual([]);
      expect(containerLog(name)).toBe('');
    } finally {
      removeContainer(name);
    }
  }, 300_000);
});

describe('a redline that shows its deletions in dark orange (the document itself uses red strikethrough)', () => {
  it('its OnlyOffice PDF passes checkPdfComplete: deletions are printed in dark orange, and a PDF missing dark orange fails', async () => {
    const { withRedStrikethrough } = await import('../fixtures/real-world');
    const pair = await buildPair(pairById('several-changes'));
    const modified = await withRedStrikethrough(pair.modified);
    const cover = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '24 November 2026 at 12:00 (UTC+00:00)' };
    const made = await makeStaticRedline(await produceTrackedChanges(pair.original, modified), pair.original, cover);
    expect(new TextDecoder().decode((await unzip(made.docx)).get('word/document.xml')!)).toContain('shown in dark orange');
    const pdf = await convertToPdf(made.docx);
    const report = await checkPdfComplete({ staticRedline: made.docx, pdf });
    expect(report.checks.filter((check) => !check.passed)).toEqual([]);
    const reading = await readPdf(pdf);
    expect(reading.chars.some((char) => char.page > 1 && char.color === 'C55A11')).toBe(true);
    // Replacing dark orange with black across all XML parts causes checkPdfComplete to fail for missing change colour.
    const files = await unzip(made.docx);
    const enc = new TextEncoder();
    const dec = new TextDecoder();
    for (const [part, bytes] of files) {
      if (part.endsWith('.xml')) files.set(part, enc.encode(dec.decode(bytes).replaceAll('C55A11', '000000')));
    }
    const missingColour = await checkPdfComplete({ staticRedline: made.docx, pdf: await convertToPdf(await zip(files)) });
    expect(missingColour.passed).toBe(false);
    expect(missingColour.checks[0]!.failure?.message).toBe('The PDF is missing the marking colour for changed text.');
  });
});

describe('a redline that shows its insertions in magenta (the document itself uses blue double underline)', () => {
  it('its OnlyOffice PDF passes checkPdfComplete: insertions are printed in magenta, and a PDF missing magenta fails', async () => {
    const { withBlueDoubleUnderline } = await import('../fixtures/real-world');
    const pair = await buildPair(pairById('several-changes'));
    const modified = await withBlueDoubleUnderline(pair.modified);
    const cover = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '24 November 2026 at 12:00 (UTC+00:00)' };
    const made = await makeStaticRedline(await produceTrackedChanges(pair.original, modified), pair.original, cover);
    expect(new TextDecoder().decode((await unzip(made.docx)).get('word/document.xml')!)).toContain('shown in magenta');
    const pdf = await convertToPdf(made.docx);
    const report = await checkPdfComplete({ staticRedline: made.docx, pdf });
    expect(report.checks.filter((check) => !check.passed)).toEqual([]);
    const reading = await readPdf(pdf);
    expect(reading.chars.some((char) => char.page > 1 && char.color === 'AA00AA')).toBe(true);
    // Replacing magenta with black across all XML parts causes checkPdfComplete to fail for missing change colour.
    const files = await unzip(made.docx);
    const enc = new TextEncoder();
    const dec = new TextDecoder();
    for (const [part, bytes] of files) {
      if (part.endsWith('.xml')) files.set(part, enc.encode(dec.decode(bytes).replaceAll('AA00AA', '000000')));
    }
    const missingColour = await checkPdfComplete({ staticRedline: made.docx, pdf: await convertToPdf(await zip(files)) });
    expect(missingColour.passed).toBe(false);
    expect(missingColour.checks[0]!.failure?.message).toBe('The PDF is missing the marking colour for changed text.');
  });
});

it('leaves no files, converter processes or logs after the changed-pages and colour cases', () => {
  expect(containerScratchFiles()).toEqual([]);
  expect(containerOfficeProcesses()).toEqual([]);
  expect(containerLog()).toBe('');
});
