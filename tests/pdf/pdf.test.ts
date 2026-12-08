/**
 * Stage 5: the PDF. These tests run the real converter container (Docker) and
 * the Checker's check 9 on its output.
 */
import { execFileSync } from 'node:child_process';
import { initialize } from 'docxodus/core';
import { rgb } from 'pdf-lib';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { checkChangedPages, checkPdf, checkPdfComplete, CHECKS_FOR } from '../../src/checker';
import { readPdf } from '../../src/checker/pdf';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { makeChangedPagesPdf, pageList } from '../../src/producer/changed-pages';
import { makePrintCopy } from '../../src/producer/print-copy';
import { produceTrackedChanges } from '../../src/producer/produce';
import { BROKEN_PDF_CASES } from '../fixtures/broken-pdf';
import { extractOf, lineFor, pageObjectsIn } from '../fixtures/changed-pages';
import { PDF_DOCUMENT_PAIRS, pdfDocumentById } from '../fixtures/pdf-documents';
import { buildLargeContract } from '../fixtures/large';
import { ALL_PAIR_SPECS, CHECK_ONLY_PAIRS, buildDocx, buildPair, pairById } from '../fixtures/pairs';
import { containerLog, containerOfficeProcesses, containerScratchFiles, convertToPdf, CONVERT_URL, DOCX_TYPE, removeContainer, runInContainer, startExtraContainer } from './container';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '23 November 2026 at 14:05 (UTC+00:00)' };

async function staticRedline(original: Uint8Array, modified: Uint8Array): Promise<Uint8Array> {
  return (await makeStaticRedline(await produceTrackedChanges(original, modified), original, COVER)).docx;
}

beforeAll(async () => {
  await initialize();
});

describe('the PDF of every generated pair passes check 9', () => {
  const pairs = [
    ...ALL_PAIR_SPECS.map((spec) => ({ id: spec.id, build: async () => buildPair(spec) })),
    ...CHECK_ONLY_PAIRS.map((spec) => ({ id: spec.id, build: async () => ({ original: await buildDocx(spec.original), modified: await buildDocx(spec.modified) }) })),
    ...PDF_DOCUMENT_PAIRS.map((spec) => ({ id: spec.id, build: spec.build })),
  ];
  it.each(pairs)('$id', async ({ build }) => {
    const pair = await build();
    const redline = await staticRedline(pair.original, pair.modified);
    const pdf = await convertToPdf(redline);
    const report = await checkPdf({ staticRedline: redline, pdf });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
    expect(report.passed).toBe(true);
    expect(report.checks.map((c) => c.id)).toEqual(CHECKS_FOR.pdf);
  });

  it('the 100-page contract', async () => {
    const contract = await buildLargeContract();
    const redline = await staticRedline(contract.original, contract.modified);
    const pdf = await convertToPdf(redline);
    const report = await checkPdf({ staticRedline: redline, pdf });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
    expect(report.checks[0]!.note).toMatch(/Compared \d{6} characters on \d+ pages\./);
  });
});

describe('deliberately wrong PDFs are caught', () => {
  it('covers words, numbers, notes, headers, clause numbers and each colour', () => {
    const ids = BROKEN_PDF_CASES.map((c) => c.id);
    for (const id of ['pdf-dropped-word', 'pdf-extra-word', 'pdf-extra-digit', 'pdf-footnote-altered', 'pdf-header-altered', 'pdf-clause-letters-wrong', 'pdf-deletion-in-black', 'pdf-insertion-in-red', 'pdf-move-in-blue']) expect(ids).toContain(id);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it.each(BROKEN_PDF_CASES)('$id ($description)', async (brokenCase) => {
    const pair = await (pdfDocumentById(brokenCase.pairId)?.build() ?? buildPair(pairById(brokenCase.pairId)));
    const genuine = await staticRedline(pair.original, pair.modified);
    // The genuine PDF of the genuine redline passes, so any failure below is caused by the damage alone.
    expect((await checkPdf({ staticRedline: genuine, pdf: await convertToPdf(genuine) })).passed).toBe(true);
    const files = await unzip(genuine);
    brokenCase.damage(files);
    const wrongPdf = await convertToPdf(await zip(files));
    const report = await checkPdf({ staticRedline: genuine, pdf: wrongPdf });
    expect(report.passed).toBe(false);
    const failed = report.checks.filter((c) => !c.passed);
    expect(failed.map((c) => c.id).sort()).toEqual([...brokenCase.caughtBy].sort());
    for (const check of failed) expect(check.failure?.message ?? '').not.toBe('');
  });

  it('a PDF of a different document, a file that is not a PDF, and a damaged PDF', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const other = await buildPair(pairById('moved-paragraph'));
    const genuine = await staticRedline(pair.original, pair.modified);
    const genuinePdf = await convertToPdf(genuine);
    const otherPdf = await convertToPdf(await staticRedline(other.original, other.modified));
    expect((await checkPdf({ staticRedline: genuine, pdf: otherPdf })).passed).toBe(false);
    expect((await checkPdf({ staticRedline: genuine, pdf: new TextEncoder().encode('not a pdf at all') })).passed).toBe(false);
    expect((await checkPdf({ staticRedline: genuine, pdf: genuinePdf.slice(0, Math.floor(genuinePdf.length / 3)) })).passed).toBe(false);
    expect((await checkPdf({ staticRedline: new TextEncoder().encode('not a docx'), pdf: genuinePdf })).passed).toBe(false);
    // And the genuine PDF of the genuine redline does pass.
    expect((await checkPdf({ staticRedline: genuine, pdf: genuinePdf })).passed).toBe(true);
  });
});

describe('the converter keeps nothing and says nothing', () => {
  const post = (body: BodyInit | null, headers: Record<string, string>, path = '/convert') => fetch(CONVERT_URL.replace('/convert', path), { method: 'POST', headers, body });

  it('refuses what is not a Word document, plainly and without converting', async () => {
    expect((await post('plain text', { 'Content-Type': 'text/plain' })).status).toBe(415);
    expect((await post('not a zip', { 'Content-Type': DOCX_TYPE })).status).toBe(400);
    expect((await post('x', { 'Content-Type': DOCX_TYPE }, '/elsewhere')).status).toBe(404);
    const tooBig = await post(new Blob([new Uint8Array(31 * 1024 * 1024)]), { 'Content-Type': DOCX_TYPE });
    expect(tooBig.status).toBe(413);
    // A zip that is not a Word document: conversion fails, with a message that says nothing about the content.
    const broken = await post(new Blob([new TextEncoder().encode('PK\u0003\u0004 this is not really a document')]), { 'Content-Type': DOCX_TYPE });
    expect(broken.status).toBe(422);
    expect(await broken.text()).toBe('The document could not be converted to PDF.');
  });

  it('answers with a PDF that browsers will not cache or reinterpret', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const response = await post(new Blob([(await staticRedline(pair.original, pair.modified)).slice().buffer]), { 'Content-Type': DOCX_TYPE });
    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('application/pdf');
    expect(response.headers.get('cache-control')).toBe('no-store');
    expect(new TextDecoder().decode(new Uint8Array(await response.arrayBuffer()).slice(0, 5))).toBe('%PDF-');
  });

  it('a caller that hangs up part-way through sending, or before the reply, leaves no trace', async () => {
    // Done from inside the container, straight to the server: Docker's port forwarding would hide a dropped connection.
    const hangUp = `
import socket
for body in (b"PK" + b"x" * 1000, b""):
    s = socket.create_connection(("127.0.0.1", 8080))
    s.sendall(b"POST /convert HTTP/1.1\\r\\nHost: x\\r\\nContent-Type: ${DOCX_TYPE}\\r\\nContent-Length: 500000\\r\\n\\r\\n" + body)
    s.close()
s = socket.create_connection(("127.0.0.1", 8080))
s.sendall(b"GET /health HTTP/1.1\\r\\nHost: x\\r\\n\\r\\n")
s.close()
print("done")`;
    expect(runInContainer(hangUp).trim()).toBe('done');
    await new Promise((resolve) => setTimeout(resolve, 500));
    expect(containerLog()).toBe('');
    // And the server is still answering.
    expect((await fetch(CONVERT_URL.replace('/convert', '/health'))).status).toBe(200);
  });

  it('three conversions at once all succeed and leave nothing', async () => {
    const pair = await buildPair(pairById('several-changes'));
    const redline = await staticRedline(pair.original, pair.modified);
    const pdfs = await Promise.all([convertToPdf(redline), convertToPdf(redline), convertToPdf(redline)]);
    for (const pdf of pdfs) expect((await checkPdf({ staticRedline: redline, pdf })).passed).toBe(true);
  });

  it('a conversion that runs out of time is stopped completely: no process, no file, no log', async () => {
    const name = 'redline-pdf-timeout-test';
    startExtraContainer(name, 8792, { CONVERT_TIMEOUT_SECONDS: '0.3' });
    try {
      const url = 'http://127.0.0.1:8792';
      for (let attempt = 0; attempt < 60; attempt++) {
        try {
          if ((await fetch(`${url}/health`)).ok) break;
        } catch {
          await new Promise((resolve) => setTimeout(resolve, 250));
        }
      }
      const pair = await buildPair(pairById('several-changes'));
      const redline = await staticRedline(pair.original, pair.modified);
      for (let i = 0; i < 3; i++) {
        const response = await fetch(`${url}/convert`, { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([redline.slice().buffer]) });
        expect(response.status).toBe(422);
        expect(await response.text()).toBe('The document could not be converted to PDF.');
      }
      await new Promise((resolve) => setTimeout(resolve, 1500));
      expect(containerOfficeProcesses(name)).toEqual([]);
      expect(containerScratchFiles(name)).toEqual([]);
      expect(containerLog(name)).toBe('');
    } finally {
      removeContainer(name);
    }
  });

  it('its own state report gives three counts and nothing else, and agrees with the search below', async () => {
    const report = await (await fetch(CONVERT_URL.replace('/convert', '/state'))).text();
    const counts = /^conversions=(\d+) files=(\d+) office_processes=(\d+)$/.exec(report);
    expect(counts, report).not.toBeNull();
    expect(Number(counts![1])).toBeGreaterThan(50); // every conversion this suite asked for was counted
    expect(Number(counts![2])).toBe(0);
    expect(Number(counts![3])).toBe(0);
  });

  it('the state report does count a file that is left behind (so a clean report means something)', async () => {
    // A converter with an ordinary writable disk, as on Cloudflare (the other tests use a read-only one).
    const name = 'redline-pdf-state';
    execFileSync('docker', ['rm', '-f', name], { stdio: 'ignore' });
    execFileSync('docker', ['run', '-d', '--name', name, '-p', '127.0.0.1:8793:8080', 'redline-pdf'], { stdio: 'ignore' });
    try {
      const state = async (): Promise<string> => (await fetch('http://127.0.0.1:8793/state')).text();
      for (let attempt = 0; attempt < 60; attempt++) {
        try {
          await state();
          break;
        } catch {
          await new Promise((resolve) => setTimeout(resolve, 250));
        }
      }
      expect(await state()).toBe('conversions=0 files=0 office_processes=0');
      // Every folder the converter's account can write to anywhere on the disk, found independently of the server.
      const writable = execFileSync('docker', ['exec', name, 'sh', '-c', 'find / -path /proc -prune -o -path /sys -prune -o -type d -writable -print 2>/dev/null; true'], { encoding: 'utf8' }).split('\n').filter(Boolean);
      expect(writable).toEqual(expect.arrayContaining(['/tmp', '/home/converter', '/run/lock']));
      // A file planted in each one, as the converter's own account, is counted.
      let planted = 0;
      for (const folder of writable) {
        execFileSync('docker', ['exec', name, 'sh', '-c', `touch "${folder}/left.docx"`]);
        planted++;
        expect(await state(), folder).toBe(`conversions=0 files=${planted} office_processes=0`);
      }
      // And a real conversion on a writable disk leaves the count where it was.
      const pair = await buildPair(pairById('one-word-change'));
      const reply = await fetch('http://127.0.0.1:8793/convert', { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([pair.modified.slice().buffer]) });
      expect(reply.status).toBe(200);
      await reply.arrayBuffer();
      expect(await state()).toBe(`conversions=1 files=${planted} office_processes=0`);
    } finally {
      removeContainer(name);
    }
  });

  it('a second list of running processes mounted by the host (as Cloudflare does) is not mistaken for files', async () => {
    // Found on the live site: Cloudflare mounts a process list at /run/cloudchamber/proc, parts of which the
    // converter's account can "write" to (its own open connections). They are not files and must not be counted.
    const name = 'redline-pdf-cloudlike';
    execFileSync('docker', ['rm', '-f', name], { stdio: 'ignore' });
    execFileSync('docker', ['run', '-d', '--name', name, '--privileged', '--user', '0', '--entrypoint', 'sh', '-p', '127.0.0.1:8794:8080', 'redline-pdf', '-c',
      'mkdir -p /run/cloudchamber/proc /run/host/bpf && mount -t proc proc /run/cloudchamber/proc && mount -t bpf bpf /run/host/bpf && chmod 1777 /run/host/bpf && mount -t tmpfs tmpfs /sys/fs/bpf && chmod 1777 /sys/fs/bpf && echo old > /tmp/existing && chown 999 /tmp/existing && exec setpriv --reuid 999 --regid 999 --clear-groups python3 -u /opt/converter/server.py'], { stdio: 'ignore' });
    try {
      const ask = async (path: string): Promise<string> => (await fetch(`http://127.0.0.1:8794${path}`)).text();
      for (let attempt = 0; attempt < 60; attempt++) {
        try {
          await ask('/state');
          break;
        } catch {
          await new Promise((resolve) => setTimeout(resolve, 250));
        }
      }
      // The layout really is there, and really is writable in places by the converter's account.
      const writable = execFileSync('docker', ['exec', '-u', '999', name, 'sh', '-c', 'find /run/cloudchamber/proc -maxdepth 3 -type d -writable 2>/dev/null | head -5; true'], { encoding: 'utf8' });
      expect(writable).toContain('/run/cloudchamber/proc/');
      const pair = await buildPair(pairById('one-word-change'));
      const reply = await fetch('http://127.0.0.1:8794/convert', { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([pair.modified.slice().buffer]) });
      expect(reply.status).toBe(200);
      await reply.arrayBuffer();
      expect(await ask('/state')).toBe('conversions=1 files=0 office_processes=0');
      const detail = await ask('/state-detail');
      expect(detail).toMatch(/^before_first=0 since_first=0 where=/);
      expect(detail).not.toContain('cloudchamber');
      expect(detail).toContain('/tmp:0');
      // A real file planted afterwards is still counted.
      execFileSync('docker', ['exec', '-u', '999', name, 'sh', '-c', 'touch /tmp/left.docx']);
      expect(await ask('/state')).toBe('conversions=1 files=1 office_processes=0');
      expect(await ask('/state-detail')).toContain('since_first=1');
      // Found by the Stage 6 review: other places an unprivileged account can keep data. Each is counted:
      // a writable special file system; a file system mounted inside /sys; a file that was already there
      // and has been written to; a block of shared memory (which is not a file at all).
      const plant = async (command: string, expected: number): Promise<void> => {
        execFileSync('docker', ['exec', '-u', '999', name, 'sh', '-c', command]);
        expect(await ask('/state'), command).toBe(`conversions=1 files=${expected} office_processes=0`);
      };
      await plant('mkdir /run/host/bpf/kept', 2);
      await plant('touch /sys/fs/bpf/kept', 3);
      await plant('echo more >> /tmp/existing', 4);
      await plant('python3 -c "import ctypes; ctypes.CDLL(None).shmget(0, 4096, 0o1600)"', 5);
      const where = await ask('/state-detail');
      expect(where).toContain('/run/host/bpf:1');
      expect(where).toContain('/sys/fs/bpf:1');
    } finally {
      removeContainer(name);
    }
  });

  it('after every conversion above, successful or not: no file is left behind, nothing is still running, and nothing was logged', () => {
    expect(containerScratchFiles()).toEqual([]);
    expect(containerOfficeProcesses()).toEqual([]);
    expect(containerLog()).toBe('');
  });
});

describe("the check the page runs: all of the redline's text is in the PDF", () => {
  const everyDocument: { id: string; build: () => Promise<{ original: Uint8Array; modified: Uint8Array }> }[] = [...ALL_PAIR_SPECS.map((spec) => ({ id: spec.id, build: () => buildPair(spec) })), ...PDF_DOCUMENT_PAIRS.map((spec) => ({ id: spec.id, build: spec.build }))];
  it.each(everyDocument)('passes on $id (LibreOffice)', async ({ build }) => {
    const pair = await build();
    const redline = await staticRedline(pair.original, pair.modified);
    const report = await checkPdfComplete({ staticRedline: redline, pdf: await convertToPdf(redline) });
    expect(report.checks.filter((c) => !c.passed)).toEqual([]);
    expect(report.passed).toBe(true);
  });

  // What it is for: text that did not reach the PDF, and changed text that lost its marking colour. What it does not see is declared too.
  const caught = ['pdf-dropped-word', 'pdf-changed-digit', 'pdf-dropped-full-stop', 'pdf-dropped-paragraph', 'pdf-deleted-text-missing', 'pdf-text-hidden', 'pdf-footnote-altered', 'pdf-endnote-altered', 'pdf-text-box-altered', 'pdf-table-cell-altered'];
  it.each(BROKEN_PDF_CASES.filter((c) => caught.includes(c.id)))('fails on $id ($description)', async (brokenCase) => {
    const pair = await (pdfDocumentById(brokenCase.pairId)?.build() ?? buildPair(pairById(brokenCase.pairId)));
    const genuine = await staticRedline(pair.original, pair.modified);
    const files = await unzip(genuine);
    brokenCase.damage(files);
    const report = await checkPdfComplete({ staticRedline: genuine, pdf: await convertToPdf(await zip(files)) });
    expect(report.passed).toBe(false);
    expect(report.checks[0]!.failure?.message).toBe("The PDF does not hold all of the redline's text.");
  });

  it('fails when changed text loses its change colour (pdf-deletion-in-black, pdf-insertion-in-red)', async () => {
    for (const id of ['pdf-deletion-in-black', 'pdf-insertion-in-red']) {
      const brokenCase = BROKEN_PDF_CASES.find((c) => c.id === id)!;
      const pair = await buildPair(pairById(brokenCase.pairId));
      const genuine = await staticRedline(pair.original, pair.modified);
      const files = await unzip(genuine);
      brokenCase.damage(files);
      const report = await checkPdfComplete({ staticRedline: genuine, pdf: await convertToPdf(await zip(files)) });
      expect(report.passed, id).toBe(false);
      expect(report.checks[0]!.failure?.message, id).toBe('The PDF is missing the marking colour for changed text.');
    }
  });

  it('does not see order or added text (declared: it finds lost text and missing change colours, it does not prove a PDF right)', async () => {
    for (const id of ['pdf-swapped-paragraphs', 'pdf-extra-word']) {
      const brokenCase = BROKEN_PDF_CASES.find((c) => c.id === id)!;
      const pair = await buildPair(pairById(brokenCase.pairId));
      const genuine = await staticRedline(pair.original, pair.modified);
      const files = await unzip(genuine);
      brokenCase.damage(files);
      expect((await checkPdfComplete({ staticRedline: genuine, pdf: await convertToPdf(await zip(files)) })).passed).toBe(true);
    }
  });

  it('a file that is not a PDF fails', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const redline = await staticRedline(pair.original, pair.modified);
    expect((await checkPdfComplete({ staticRedline: redline, pdf: new TextEncoder().encode('not a pdf') })).passed).toBe(false);
  });
});

describe("the other converter (OnlyOffice's), chosen by one setting", () => {
  const name = 'redline-pdf-onlyoffice-test';
  const url = 'http://127.0.0.1:8793';
  const post = (docx: Uint8Array): Promise<Response> => fetch(`${url}/convert`, { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([docx.slice().buffer]) });

  it('converts every generated pair, every PDF test document and the 100-page contract to a PDF holding all of the redline\'s text, and leaves no file, process or log', async () => {
    startExtraContainer(name, 8793, { CONVERTER: 'onlyoffice' });
    try {
      for (let attempt = 0; attempt < 60; attempt++) {
        try {
          if ((await fetch(`${url}/health`)).ok) break;
        } catch {
          await new Promise((resolve) => setTimeout(resolve, 250));
        }
      }
      const documents = [
        ...(await Promise.all(ALL_PAIR_SPECS.map(async (spec) => ({ id: spec.id, ...(await buildPair(spec)) })))),
        ...(await Promise.all(PDF_DOCUMENT_PAIRS.map(async (spec) => ({ id: spec.id, ...(await spec.build()) })))),
        { id: 'the 100-page contract', ...(await buildLargeContract()) },
      ];
      const failures: string[] = [];
      for (const pair of documents) {
        const redline = await staticRedline(pair.original, pair.modified);
        const reply = await post(await makePrintCopy(redline));
        expect(reply.status).toBe(200);
        const pdf = new Uint8Array(await reply.arrayBuffer());
        expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-');
        expect(new TextDecoder('latin1').decode(pdf)).toContain('ONLYOFFICE');
        // The check the page runs: all of the redline's text is in the PDF.
        const report = await checkPdfComplete({ staticRedline: redline, pdf });
        expect(report.checks.map((c) => c.id)).toEqual(['pdf-complete']);
        if (!report.passed) failures.push(`${pair.id}: ${report.checks[0]!.failure?.found ?? report.checks[0]!.failure?.message}`);
      }
      // One known fault of OnlyOffice's converter, found by this very check and left standing: a sharp s set in
      // capitals ("Hauptstraße") is printed as one S ("HAUPTSTRASE"). German is outside the product's languages
      // (English and French; owner's decision, 2 December 2026). Everything else must hold all of its text.
      expect(failures).toEqual(['special-characters: 1 fewer: "s" 1 time']);
      expect((await post(new TextEncoder().encode('PK not a document'))).status).toBe(422);
      expect(await (await fetch(`${url}/state`)).text()).toMatch(/^conversions=\d+ files=0 office_processes=0$/);
      expect(containerScratchFiles(name)).toEqual([]);
      expect(containerOfficeProcesses(name)).toEqual([]);
      expect(containerLog(name)).toBe('');
    } finally {
      removeContainer(name);
    }
  }, 300_000);
});

describe("the changed-pages PDF, cut from each converter's own PDFs", () => {
  const name = 'redline-pdf-onlyoffice-pages-test';
  const url = 'http://127.0.0.1:8795';
  const viaOnlyOffice = async (docx: Uint8Array): Promise<Uint8Array> => {
    const reply = await fetch(`${url}/convert`, { method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([(await makePrintCopy(docx)).slice().buffer]) });
    if (!reply.ok) throw new Error(`conversion failed with status ${reply.status}`);
    return new Uint8Array(await reply.arrayBuffer());
  };
  const converters: { converter: string; convert: (docx: Uint8Array) => Promise<Uint8Array> }[] = [
    { converter: 'OnlyOffice (the live site\'s)', convert: viaOnlyOffice },
    { converter: 'LibreOffice', convert: convertToPdf },
  ];
  // A contract of some twelve pages with three changes: near the start, in the middle and at the very end.
  const clause = (n: number, days = 'thirty'): string => `Clause ${n}. The Supplier shall deliver the services described in schedule ${n} within ${days} Business Days of the request, and the Customer shall pay for them within ${days} days of the invoice for schedule ${n}.`;
  const contract = (changed: number[]) => buildDocx({ blocks: Array.from({ length: 300 }, (_, i) => ({ kind: 'p' as const, text: clause(i + 1, changed.includes(i + 1) ? 'sixty' : 'thirty') })) });
  /** The pages after the cover on which some text is printed in the colour of an insertion, a deletion or a move: found here from the text, not from the lines. */
  const pagesWithChangedText = async (pdf: Uint8Array): Promise<number[]> => [...new Set((await readPdf(pdf)).chars.filter((char) => char.page > 1 && ['0000FF', 'FF0000', '008000'].includes(char.color)).map((char) => char.page))].sort((a, b) => a - b);

  beforeAll(async () => {
    startExtraContainer(name, 8795, { CONVERTER: 'onlyoffice' });
    for (let attempt = 0; attempt < 60; attempt++) {
      try {
        if ((await fetch(`${url}/health`)).ok) return;
      } catch {
        await new Promise((resolve) => setTimeout(resolve, 250));
      }
    }
  }, 60_000);
  afterAll(() => removeContainer(name));

  it.each(converters)('$converter: three changes in a long contract give the cover page and the three pages they are on; a changed page left out, or a page altered, is refused', async ({ convert }) => {
    const redline = await staticRedline(await contract([]), await contract([4, 150, 300]));
    const pdf = await convert(redline);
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

  it.each(converters)('$converter: a header and a footer that change on every page keep the first page; the change in the text keeps its own', async ({ convert }) => {
    const withFurniture = async (changed: number[], draft: number, year: number): Promise<Uint8Array> =>
      buildDocx({ blocks: Array.from({ length: 300 }, (_, i) => ({ kind: 'p' as const, text: clause(i + 1, changed.includes(i + 1) ? 'sixty' : 'thirty') })), header: `Draft ${draft} - Confidential`, footer: `Alpha Holdings Limited ${year}` });
    const redline = await staticRedline(await withFurniture([], 1, 2025), await withFurniture([150], 2, 2026));
    const pdf = await convert(redline);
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
    const wrong = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, later, { text: lineFor(pageList(later), made.total), then: 'A change in a header or footer is shown on the first page it appears on, not on every page.', y: 300 }) });
    expect(wrong.checks.filter((c) => !c.passed).map((c) => c.id)).toEqual(['changed-pages-kept']);
    expect(wrong.checks[0]!.failure?.message).toMatch(/^Page 2 of the PDF holds a marked change and is not in the changed-pages PDF/);
    const silent = await checkChangedPages({ staticRedline: redline, pdf, changedPages: await extractOf(pdf, made.kept, { text: lineFor(pageList(made.kept), made.total), y: 300 }) });
    expect(silent.checks[1]!.failure?.message).toMatch(/^What the first page of the changed-pages PDF says it holds is not what it holds/);
  }, 180_000);

  it.each(converters)('$converter: a clause divided in two and two joined, with no word changed: each note is printed and its page is a changed page', async ({ convert }) => {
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
    const pdf = await convert(redline);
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
    const lacking = await checkPdfComplete({ staticRedline: redline, pdf: await convert(await zip(files)) });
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

  it.each(converters)('$converter: for every generated pair, every PDF test document and the 100-page contract, the file is cut and the Checker passes it', async ({ convert }) => {
    const documents = [
      ...(await Promise.all(ALL_PAIR_SPECS.map(async (spec) => ({ id: spec.id, ...(await buildPair(spec)) })))),
      ...(await Promise.all(PDF_DOCUMENT_PAIRS.map(async (spec) => ({ id: spec.id, ...(await spec.build()) })))),
      { id: 'the 100-page contract', ...(await buildLargeContract()) },
    ];
    const failures: string[] = [];
    let cutShorter = 0;
    for (const pair of documents) {
      const redline = await staticRedline(pair.original, pair.modified);
      const pdf = await convert(redline);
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
  const url = 'http://127.0.0.1:8794';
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
    startExtraContainer(name, 8794, { CONVERTER: 'onlyoffice' });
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
  it('its PDF passes check 9: deletions are printed in dark orange, and the document\'s own red text is not taken for a change', async () => {
    const { withRedStrikethrough } = await import('../fixtures/real-world');
    const pair = await buildPair(pairById('several-changes'));
    const modified = await withRedStrikethrough(pair.modified);
    const cover = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '24 November 2026 at 12:00 (UTC+00:00)' };
    const made = await makeStaticRedline(await produceTrackedChanges(pair.original, modified), pair.original, cover);
    expect(new TextDecoder().decode((await unzip(made.docx)).get('word/document.xml')!)).toContain('shown in dark orange');
    const report = await checkPdf({ staticRedline: made.docx, pdf: await convertToPdf(made.docx) });
    expect(report.checks.filter((check) => !check.passed)).toEqual([]);
    // The same PDF checked against a red redline of the plain pair must not pass: the colours are really compared.
    const red = await makeStaticRedline(await produceTrackedChanges(pair.original, pair.modified), pair.original, cover);
    expect((await checkPdf({ staticRedline: red.docx, pdf: await convertToPdf(made.docx) })).passed).toBe(false);
  });
});

describe('a redline that shows its insertions in magenta (the document itself uses blue double underline)', () => {
  it('its PDF passes check 9: insertions are printed in magenta, and the document\'s own blue text is not taken for a change', async () => {
    const { withBlueDoubleUnderline } = await import('../fixtures/real-world');
    const pair = await buildPair(pairById('several-changes'));
    const modified = await withBlueDoubleUnderline(pair.modified);
    const cover = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '24 November 2026 at 12:00 (UTC+00:00)' };
    const made = await makeStaticRedline(await produceTrackedChanges(pair.original, modified), pair.original, cover);
    expect(new TextDecoder().decode((await unzip(made.docx)).get('word/document.xml')!)).toContain('shown in magenta');
    const report = await checkPdf({ staticRedline: made.docx, pdf: await convertToPdf(made.docx) });
    expect(report.checks.filter((check) => !check.passed)).toEqual([]);
    // The same PDF checked against a blue redline of the plain pair must not pass: the colours are really compared.
    const blue = await makeStaticRedline(await produceTrackedChanges(pair.original, pair.modified), pair.original, cover);
    expect((await checkPdf({ staticRedline: blue.docx, pdf: await convertToPdf(made.docx) })).passed).toBe(false);
  });
});
