import { describe, expect, it } from 'vitest';
import {
  deserializeDialogPayload,
  DialogChunkAssembler,
  encodeDialogChunks,
  parseDialogSessionFromHash,
  serializeDialogPayload,
  type DialogViewerPayload,
} from '../../src/addin/dialog-channel';

function samplePayload(): DialogViewerPayload {
  const staticBytes = new Uint8Array(600);
  const trackedBytes = new Uint8Array(400);
  for (let i = 0; i < staticBytes.length; i++) staticBytes[i] = i & 0xff;
  for (let i = 0; i < trackedBytes.length; i++) trackedBytes[i] = (255 - i) & 0xff;

  return {
    pairKind: 'docx-docx',
    hostKind: 'word',
    originalName: 'Original MSA.docx',
    modifiedName: 'Modified MSA.docx',
    comparedAt: '22 December 2026 at 09:00 (UTC+00:00)',
    counts: { insertions: 2, deletions: 1, moves: 0, formattingChanges: 3 },
    staticRedlineHtml: '<div class="docx-wrapper"><p>Sample redline content with Unicode § 7.2 — $300,000</p></div>',
    staticRedlineDocx: staticBytes,
    trackedChangesDocx: trackedBytes,
    reports: {
      'static-redline': {
        output: 'static-redline',
        passed: true,
        checks: [{ id: 'no-tracked-changes', title: 'No tracked changes remain', passed: true }],
      },
    },
  };
}

describe('addin ephemeral dialog channel', () => {
  it('round-trips DialogViewerPayload with binary Uint8Arrays', () => {
    const original = samplePayload();
    const raw = serializeDialogPayload(original);
    const decoded = deserializeDialogPayload(raw);

    expect(decoded.pairKind).toBe('docx-docx');
    expect(decoded.hostKind).toBe('word');
    expect(decoded.originalName).toBe('Original MSA.docx');
    expect(decoded.counts).toEqual(original.counts);
    expect(decoded.staticRedlineHtml).toBe(original.staticRedlineHtml);
    expect(decoded.staticRedlineDocx).toEqual(original.staticRedlineDocx);
    expect(decoded.trackedChangesDocx).toEqual(original.trackedChangesDocx);
    expect(decoded.reports).toEqual(original.reports);
  });

  it('chunks and reassembles payloads out of order, clearing buffered strings immediately', () => {
    const payload = samplePayload();
    const chunks = encodeDialogChunks('sess-123', payload, 512);
    expect(chunks.length).toBeGreaterThan(2);

    const assembler = new DialogChunkAssembler('sess-123');
    // Feed in reverse order to verify out-of-order reassembly.
    for (let i = chunks.length - 1; i > 0; i--) {
      expect(assembler.accept(chunks[i]!)).toBeUndefined();
    }
    const result = assembler.accept(chunks[0]!);
    expect(result).toBeDefined();
    expect(result?.staticRedlineDocx).toEqual(payload.staticRedlineDocx);
    expect(result?.trackedChangesDocx).toEqual(payload.trackedChangesDocx);
    expect(result?.staticRedlineHtml).toBe(payload.staticRedlineHtml);

    // Subsequent chunks after completion are ignored (buffer cleared).
    expect(assembler.accept(chunks[0]!)).toBeUndefined();
  });

  it('ignores messages from other sessions and safely ignores malformed JSON', () => {
    const payload = samplePayload();
    const foreign = encodeDialogChunks('other-session', payload, 512);
    const assembler = new DialogChunkAssembler('my-session');
    for (const msg of foreign) expect(assembler.accept(msg)).toBeUndefined();
    expect(assembler.accept('{not valid json')).toBeUndefined();
    expect(assembler.accept(JSON.stringify({ type: 'ready', sessionId: 'my-session' }))).toBeUndefined();
  });

  it('parses session IDs safely from location hash', () => {
    expect(parseDialogSessionFromHash('#session=abc-123')).toBe('abc-123');
    expect(parseDialogSessionFromHash('#foo=bar&session=9b25-7e10')).toBe('9b25-7e10');
    expect(parseDialogSessionFromHash('')).toBeUndefined();
    expect(parseDialogSessionFromHash('#other=1')).toBeUndefined();
    expect(parseDialogSessionFromHash('#session=')).toBeUndefined();
  });
});
