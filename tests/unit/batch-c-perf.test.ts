/**
 * Batch C regression tests (selective ZIP, single-pass upload inspection,
 * Checker UploadCache sharing, and Worker crash recovery).
 */
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it, vi } from 'vitest';
import { checkStaticRedline, checkTrackedChanges, createUploadCache } from '../../src/checker';
import { CheckerClient } from '../../src/checker/checker-client';
import { DocxPackage } from '../../src/checker/package';
import { listZipEntries, unzip, zip } from '../../src/common/zip';
import { CompareClient } from '../../src/producer/compare-client';
import { inspectUploadBytes } from '../../src/producer/inspect-upload';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '08 December 2026 at 12:00 UTC' };
const enc = new TextEncoder();
const dec = new TextDecoder();

/** Corrupt the compressed payload of one stored/deflated ZIP entry so decompressing it throws, without changing the central directory name. */
async function docxWithCorruptMedia(baseDocx: Uint8Array, mediaName = 'word/media/huge.png'): Promise<Uint8Array> {
  const files = await unzip(baseDocx);
  // Make the media payload long enough that DEFLATE produces genuine compressed blocks.
  const payload = new Uint8Array(2048);
  for (let i = 0; i < payload.length; i++) payload[i] = (i * 37) & 0xff;
  files.set(mediaName, payload);
  const raw = await zip(files);
  const needle = enc.encode(mediaName);
  // Find the local file header (PK\x03\x04) containing mediaName and scramble bytes right after its filename.
  for (let i = 0; i < raw.length - needle.length - 30; i++) {
    if (raw[i] === 0x50 && raw[i + 1] === 0x4b && raw[i + 2] === 0x03 && raw[i + 3] === 0x04) {
      const nameLen = raw[i + 26]! | (raw[i + 27]! << 8);
      const extraLen = raw[i + 28]! | (raw[i + 29]! << 8);
      if (nameLen === needle.length && needle.every((b, k) => raw[i + 30 + k] === b)) {
        const dataStart = i + 30 + nameLen + extraLen;
        for (let k = 0; k < 24 && dataStart + k < raw.length; k++) raw[dataStart + k] = raw[dataStart + k]! ^ 0xff;
        return raw;
      }
    }
  }
  throw new Error('local file header not found');
}

class FakeWorker {
  onmessage: ((event: MessageEvent) => void) | null = null;
  onerror: ((event: Event) => void) | null = null;
  onmessageerror: ((event: Event) => void) | null = null;
  terminated = false;
  posted: unknown[] = [];

  constructor(private readonly onPost: (msg: { id: number; type: string }, worker: FakeWorker) => void) {}

  postMessage(msg: { id: number; type: string }): void {
    this.posted.push(msg);
    this.onPost(msg, this);
  }

  terminate(): void {
    this.terminated = true;
  }

  emitMessage(data: unknown): void {
    this.onmessage?.({ data } as MessageEvent);
  }

  emitError(message = 'worker crashed'): void {
    this.onerror?.({ message } as unknown as Event);
  }

  emitMessageError(): void {
    this.onmessageerror?.({} as Event);
  }
}

beforeAll(async () => {
  await initialize();
});

describe('selective ZIP, upload inspection, UploadCache, and worker recovery (Batch C)', () => {
  it('listZipEntries and selective unzip() avoid decompressing filtered-out entries such as word/media/*', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const corruptedMedia = await docxWithCorruptMedia(pair.original, 'word/media/broken.png');

    // Full unzip must fail because word/media/broken.png has a corrupted compressed stream:
    await expect(unzip(corruptedMedia)).rejects.toThrow();

    // Central-directory listing and selective unzip skip word/media/* cleanly:
    const names = await listZipEntries(corruptedMedia);
    expect(names).toContain('word/media/broken.png');
    expect(names).toContain('word/document.xml');

    const selective = await unzip(corruptedMedia, (name) => !name.startsWith('word/media/'));
    expect(selective.has('word/media/broken.png')).toBe(false);
    expect(selective.has('word/document.xml')).toBe(true);
    expect(dec.decode(selective.get('word/document.xml')!)).toContain('<w:document');
  });

  it('inspectUploadBytes validates structure, counts main text bytes, and detects tracked changes in one selective pass', async () => {
    const pair = await buildPair(pairById('one-word-change'));
    const files = await unzip(pair.original);
    // Add tracked change inside a header part and also attach a corrupt media blob that must NOT be decompressed:
    files.set('word/header1.xml', enc.encode('<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:ins w:id="1" w:author="x" w:date="2026-12-08T00:00:00Z"><w:r><w:t>Draft</w:t></w:r></w:ins></w:p></w:hdr>'));
    const withMedia = await docxWithCorruptMedia(await zip(files), 'word/media/giant.png');

    const inspected = await inspectUploadBytes(withMedia);
    expect(inspected.valid).toBe(true);
    expect(inspected.hasTrackedChanges).toBe(true);
    expect(inspected.mainTextBytes).toBe(files.get('word/document.xml')!.length);

    // Mixed-case [content_types].xml + word/Document.XML still passes as valid:
    const cleanFiles = await unzip(pair.original);
    const mixed = new Map<string, Uint8Array>();
    for (const [n, b] of cleanFiles) {
      if (n === '[Content_Types].xml') mixed.set('[content_types].xml', b);
      else if (n === 'word/document.xml') mixed.set('word/Document.XML', b);
      else mixed.set(n, b);
    }
    const inspectedMixed = await inspectUploadBytes(await zip(mixed));
    expect(inspectedMixed.valid).toBe(true);
    expect(inspectedMixed.hasTrackedChanges).toBe(false);
    expect(inspectedMixed.mainTextBytes).toBe(cleanFiles.get('word/document.xml')!.length);

    // Missing document part or invalid bytes returns valid: false without throwing:
    const noDoc = new Map(cleanFiles);
    noDoc.delete('word/document.xml');
    expect((await inspectUploadBytes(await zip(noDoc))).valid).toBe(false);
    expect((await inspectUploadBytes(enc.encode('not a zip'))).valid).toBe(false);
  });

  it('Checker UploadCache shares opened & parsed original/modified packages across checkTrackedChanges and checkStaticRedline', async () => {
    const pair = await buildPair(pairById('several-changes'));
    const tracked = await produceTrackedChanges(pair.original, pair.modified);
    const staticOut = await makeStaticRedline(tracked, pair.original, COVER);

    const openSpy = vi.spyOn(DocxPackage, 'open');
    const uploads = createUploadCache(pair.original, pair.modified);
    const [trackedReport, staticReport] = await Promise.all([
      checkTrackedChanges({ original: pair.original, modified: pair.modified, output: tracked, uploads }),
      checkStaticRedline({ original: pair.original, modified: pair.modified, output: staticOut.docx, ...COVER, uploads }),
    ]);

    expect(trackedReport.passed).toBe(true);
    expect(staticReport.passed).toBe(true);
    // Original (1) + modified (1) + tracked output (1) + static output (1) = 4 opens total (NOT 6!).
    expect(openSpy).toHaveBeenCalledTimes(4);
    openSpy.mockRestore();

    const uncachedStatic = await checkStaticRedline({ original: pair.original, modified: pair.modified, output: staticOut.docx, ...COVER });
    expect(staticReport.checks.map((c) => [c.id, c.passed])).toEqual(uncachedStatic.checks.map((c) => [c.id, c.passed]));
  });

  it('CompareClient auto-respawns on worker crash (onerror / onmessageerror) and rejects permanently after terminate()', async () => {
    const spawned: FakeWorker[] = [];
    const client = new CompareClient(() => {
      const w = new FakeWorker((msg, self) => {
        if (msg.id === 1 || msg.id === 3) return; // caller simulates crash
        queueMicrotask(() => self.emitMessage({ type: 'compared', id: msg.id, trackedChanges: new ArrayBuffer(4), engineMs: 12 }));
      });
      spawned.push(w);
      return w as unknown as Worker;
    });
    expect(spawned).toHaveLength(1);

    const p1 = client.compare(new Uint8Array([1]), new Uint8Array([2]));
    spawned[0]!.emitError('WASM OOM');
    await expect(p1).rejects.toThrow('WASM OOM');
    expect(spawned[0]!.terminated).toBe(true);

    // Next request respawns worker #2 cleanly:
    const res2 = await client.compare(new Uint8Array([1]), new Uint8Array([2]));
    expect(spawned).toHaveLength(2);
    expect(res2.engineMs).toBe(12);

    // messageerror also cleans up and allows recovery on worker #3:
    const p3 = client.compare(new Uint8Array([1]), new Uint8Array([2]));
    spawned[1]!.emitMessageError();
    await expect(p3).rejects.toThrow();
    expect(spawned[1]!.terminated).toBe(true);

    const res4 = await client.compare(new Uint8Array([1]), new Uint8Array([2]));
    expect(spawned).toHaveLength(3);
    expect(res4.engineMs).toBe(12);

    client.terminate();
    expect(spawned[2]!.terminated).toBe(true);
    await expect(client.compare(new Uint8Array([1]), new Uint8Array([2]))).rejects.toThrow();
    expect(spawned).toHaveLength(3);
  });

  it('CheckerClient auto-respawns on worker crash (onerror / onmessageerror) and rejects permanently after terminate()', async () => {
    const spawned: FakeWorker[] = [];
    const client = new CheckerClient(() => {
      const w = new FakeWorker((msg, self) => {
        if (msg.id === 1 || msg.id === 3) return;
        queueMicrotask(() => self.emitMessage({ type: 'checked', id: msg.id, report: { output: 'tracked-changes', passed: true, checks: [] } }));
      });
      spawned.push(w);
      return w as unknown as Worker;
    });
    expect(spawned).toHaveLength(1);

    const p1 = client.checkTrackedChanges({ original: new Uint8Array([1]), modified: new Uint8Array([2]), output: new Uint8Array([3]) });
    spawned[0]!.emitError('Checker crashed');
    await expect(p1).rejects.toThrow('Checker crashed');
    expect(spawned[0]!.terminated).toBe(true);

    const r2 = await client.checkTrackedChanges({ original: new Uint8Array([1]), modified: new Uint8Array([2]), output: new Uint8Array([3]) });
    expect(spawned).toHaveLength(2);
    expect(r2.passed).toBe(true);

    const p3 = client.checkPdfComplete({ staticRedline: new Uint8Array([1]), pdf: new Uint8Array([2]) });
    spawned[1]!.emitMessageError();
    await expect(p3).rejects.toThrow();
    expect(spawned[1]!.terminated).toBe(true);

    const r4 = await client.checkPdfComplete({ staticRedline: new Uint8Array([1]), pdf: new Uint8Array([2]) });
    expect(spawned).toHaveLength(3);
    expect(r4.passed).toBe(true);

    client.terminate();
    expect(spawned[2]!.terminated).toBe(true);
    await expect(client.checkTrackedChanges({ original: new Uint8Array([1]), modified: new Uint8Array([2]), output: new Uint8Array([3]) })).rejects.toThrow();
    expect(spawned).toHaveLength(3);
  });
});
