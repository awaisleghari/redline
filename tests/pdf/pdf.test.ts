/**
 * Stage 5 / PR 4: the PDF. These tests run the real OnlyOffice converter
 * container (Docker) and the Checker (`checkPdfComplete`, `checkChangedPages`).
 */
import { execFileSync } from 'node:child_process';
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkPdfComplete, CHECKS_FOR } from '../../src/checker';
import { readPdf } from '../../src/checker/pdf';
import { unzip, zip } from '../../src/common/zip';
import { BROKEN_PDF_CASES } from '../fixtures/broken-pdf';
import { PDF_DOCUMENT_PAIRS, pdfDocumentById } from '../fixtures/pdf-documents';
import { buildLargeContract } from '../fixtures/large';
import { ALL_PAIR_SPECS, CHECK_ONLY_PAIRS, buildDocx, buildPair, pairById } from '../fixtures/pairs';
import { containerLog, containerOfficeProcesses, containerScratchFiles, convertToPdf, CONVERT_URL, DOCX_TYPE, removeContainer, runInContainer, startExtraContainer } from './container';
import { staticRedline, convertedPairs } from './redline-fixtures';

beforeAll(async () => {
  await initialize();
});

describe("the check the page runs (OnlyOffice): all of the redline's text and change colours are in the PDF", () => {
  it("converts every generated pair, every PDF test document and the 100-page contract to a PDF holding all of the redline's text", async () => {
    const documents = [
      ...(await Promise.all(ALL_PAIR_SPECS.map(async (spec) => ({ id: spec.id, ...(await buildPair(spec)) })))),
      ...(await Promise.all(CHECK_ONLY_PAIRS.map(async (spec) => ({ id: spec.id, ...(await buildDocx(spec.original).then(async (original) => ({ original, modified: await buildDocx(spec.modified) }))) })))),
      ...(await Promise.all(PDF_DOCUMENT_PAIRS.map(async (spec) => ({ id: spec.id, ...(await spec.build()) })))),
      { id: 'the 100-page contract', ...(await buildLargeContract()) },
    ];
    const failures: string[] = [];
    for await (const { pair, redline, pdf } of convertedPairs(documents)) {
      expect(new TextDecoder().decode(pdf.subarray(0, 5)), pair.id).toBe('%PDF-');
      expect(new TextDecoder('latin1').decode(pdf), pair.id).toContain('ONLYOFFICE');
      const report = await checkPdfComplete({ staticRedline: redline, pdf });
      expect(report.checks.map((c) => c.id), pair.id).toEqual(CHECKS_FOR.pdf);
      if (!report.passed) failures.push(`${pair.id}: ${report.checks[0]!.failure?.found ?? report.checks[0]!.failure?.message}`);
    }
    // One known fault of OnlyOffice's converter, found by this very check and left standing: a sharp s set in
    // capitals ("Hauptstraße") is printed as one S ("HAUPTSTRASE"). German is outside the product's languages
    // (English and French; owner's decision, 2 December 2026). Everything else must hold all of its text.
    expect(failures).toEqual(['special-characters: 1 fewer: "s" 1 time']);
  }, 300_000);

  // What it is for: text that did not reach the PDF, and changed text that lost its marking colour. What it does not see is declared too.
  // Note: `pdf-text-hidden` (<w:vanish/>) is omitted from `caught` because OnlyOffice prints hidden text visibly, so the PDF still holds all of the redline's text.
  const caught = ['pdf-dropped-word', 'pdf-changed-digit', 'pdf-dropped-full-stop', 'pdf-dropped-paragraph', 'pdf-deleted-text-missing', 'pdf-footnote-altered', 'pdf-endnote-altered', 'pdf-text-box-altered', 'pdf-table-cell-altered'];
  it.each(BROKEN_PDF_CASES.filter((c) => caught.includes(c.id)))('fails on $id ($description)', async (brokenCase) => {
    const pair = await (pdfDocumentById(brokenCase.pairId)?.build() ?? buildPair(pairById(brokenCase.pairId)));
    const genuine = await staticRedline(pair.original, pair.modified);
    const files = await unzip(genuine);
    brokenCase.damage(files);
    const report = await checkPdfComplete({ staticRedline: genuine, pdf: await convertToPdf(await zip(files)) });
    expect(report.passed).toBe(false);
    expect(report.checks[0]!.failure?.message).toBe("The PDF does not hold all of the redline's text.");
  });

  it('OnlyOffice prints <w:vanish/> hidden text visibly (unlike LibreOffice), so the PDF still holds all text and passes checkPdfComplete', async () => {
    const hiddenCase = BROKEN_PDF_CASES.find((c) => c.id === 'pdf-text-hidden')!;
    const pair = await buildPair(pairById(hiddenCase.pairId));
    const genuine = await staticRedline(pair.original, pair.modified);
    const files = await unzip(genuine);
    hiddenCase.damage(files);
    const pdf = await convertToPdf(await zip(files));
    const reading = await readPdf(pdf);
    expect(reading.chars.map((c) => c.c).join('')).toContain('EnglandandWales');
    expect((await checkPdfComplete({ staticRedline: genuine, pdf })).passed).toBe(true);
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

  it('a PDF of a different document, a file that is not a PDF, a truncated PDF, and a non-docx fail', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const other = await buildPair(pairById('moved-paragraph'));
    const genuine = await staticRedline(pair.original, pair.modified);
    const genuinePdf = await convertToPdf(genuine);
    const otherPdf = await convertToPdf(await staticRedline(other.original, other.modified));
    expect((await checkPdfComplete({ staticRedline: genuine, pdf: otherPdf })).passed).toBe(false);
    expect((await checkPdfComplete({ staticRedline: genuine, pdf: new TextEncoder().encode('not a pdf at all') })).passed).toBe(false);
    expect((await checkPdfComplete({ staticRedline: genuine, pdf: genuinePdf.slice(0, Math.floor(genuinePdf.length / 3)) })).passed).toBe(false);
    expect((await checkPdfComplete({ staticRedline: new TextEncoder().encode('not a docx'), pdf: genuinePdf })).passed).toBe(false);
    expect((await checkPdfComplete({ staticRedline: genuine, pdf: genuinePdf })).passed).toBe(true);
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
    for (const pdf of pdfs) expect((await checkPdfComplete({ staticRedline: redline, pdf })).passed).toBe(true);
  });

  it('a conversion that runs out of time is stopped completely: no process, no file, no log', async () => {
    const name = 'redline-pdf-timeout-test';
    // A warm x2t can finish this document within 300 ms. Give the real
    // process just 10 ms after Popen returns, well below its startup time.
    startExtraContainer(name, 8792, { CONVERT_TIMEOUT_SECONDS: '0.01' });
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
      // A malformed input would also return 422. Prove the exact bytes
      // convert successfully at the normal deadline before testing cleanup.
      const request = () => ({ method: 'POST', headers: { 'Content-Type': DOCX_TYPE }, body: new Blob([redline.slice().buffer]) });
      const control = await fetch(CONVERT_URL, request());
      expect(control.status).toBe(200);
      expect(new TextDecoder().decode((await control.arrayBuffer()).slice(0, 5))).toBe('%PDF-');
      for (let i = 0; i < 3; i++) {
        const response = await fetch(`${url}/convert`, request());
        expect(response.status).toBe(422);
        expect(await response.text()).toBe('The document could not be converted to PDF.');
      }
      await new Promise((resolve) => setTimeout(resolve, 1500));
      const state = await fetch(`${url}/state`);
      expect(state.status).toBe(200);
      expect((await state.text()).trim()).toBe('conversions=3 files=0 office_processes=0');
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
