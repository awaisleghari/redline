import { describe, expect, it, vi } from 'vitest';
import type { OfficeDocumentApi, OfficeFileHandle, OfficeSlice, WordGlobal } from '../../src/addin/office-types';
import {
  extractWordFileName,
  FALLBACK_SLICE_SIZE,
  openDocxInWord,
  PRIMARY_SLICE_SIZE,
  readActiveWordDocument,
} from '../../src/addin/word-host';

function makeDocApi(opts: {
  url?: string;
  slices?: Array<OfficeSlice['data']>;
  rejectPrimarySlice?: boolean;
  failBothGetFile?: boolean;
  failSliceAt?: number;
  throwSliceAt?: number;
  failClose?: boolean;
}) {
  const requestedSliceSizes: number[] = [];
  let closeCalls = 0;

  const docApi: OfficeDocumentApi = {
    url: opts.url,
    getFileAsync(_fileType, options, callback) {
      requestedSliceSizes.push(options.sliceSize ?? -1);
      if (opts.failBothGetFile || (opts.rejectPrimarySlice && options.sliceSize === PRIMARY_SLICE_SIZE)) {
        callback({
          status: 'failed',
          value: undefined as unknown as OfficeFileHandle,
          error: { message: 'Slice size rejected' },
        });
        return;
      }
      const slices = opts.slices ?? [];
      const handle: OfficeFileHandle = {
        sliceCount: slices.length,
        size: slices.reduce((sum, s) => sum + (typeof s === 'string' ? s.length : 'byteLength' in s ? s.byteLength : s.length), 0),
        getSliceAsync(index, sliceCb) {
          if (opts.throwSliceAt === index) {
            throw new Error(`Sync slice crash at ${index}`);
          }
          if (opts.failSliceAt === index) {
            sliceCb({
              status: 'failed',
              value: undefined as unknown as OfficeSlice,
              error: { message: `Slice ${index} failed` },
            });
            return;
          }
          sliceCb({
            status: 'succeeded',
            value: {
              index,
              size: 0,
              data: slices[index]!,
            },
          });
        },
        closeAsync(closeCb) {
          closeCalls++;
          if (opts.failClose) {
            closeCb({ status: 'failed', value: undefined, error: { message: 'close failed' } });
          } else {
            closeCb({ status: 'succeeded', value: undefined });
          }
        },
      };
      callback({ status: 'succeeded', value: handle });
    },
  };

  return {
    docApi,
    requestedSliceSizes,
    getCloseCalls: () => closeCalls,
  };
}

describe('extractWordFileName', () => {
  it('returns Current Document.docx for missing or blank URLs', () => {
    expect(extractWordFileName(undefined)).toBe('Current Document.docx');
    expect(extractWordFileName(null)).toBe('Current Document.docx');
    expect(extractWordFileName('   ')).toBe('Current Document.docx');
  });

  it('extracts decoded filename from SharePoint, HTTPS, macOS, and Windows paths', () => {
    expect(
      extractWordFileName('https://firm.sharepoint.com/sites/deals/Shared%20Documents/MSA%20v3.docx?web=1#top'),
    ).toBe('MSA v3.docx');
    expect(extractWordFileName('C:\\Users\\lawyer\\Contracts\\NDA_Final.docx')).toBe('NDA_Final.docx');
    expect(extractWordFileName('/Users/lawyer/Documents/Draft%20Agreement')).toBe('Draft Agreement.docx');
    expect(extractWordFileName('https://example.com/bad%E0%A4%A.docx')).toBe('bad%E0%A4%A.docx');
  });
});

describe('readActiveWordDocument', () => {
  it('reads multi-slice documents (number[], Uint8Array, ArrayBuffer, base64 string), reports progress, and closes file', async () => {
    const mock = makeDocApi({
      url: 'https://firm.sharepoint.com/docs/SPA%20Execution.docx',
      slices: [
        [0x50, 0x4b, 0x03],
        new Uint8Array([0x04, 0x14]),
        new Uint8Array([0x00, 0x08]).buffer,
        Buffer.from([0x00, 0x09]).toString('base64'),
      ],
    });
    const progress: Array<[number, number]> = [];

    const doc = await readActiveWordDocument(mock.docApi, (done, total) => progress.push([done, total]));

    expect(doc.name).toBe('SPA Execution.docx');
    expect(doc.bytes).toEqual(new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00, 0x08, 0x00, 0x09]));
    expect(mock.requestedSliceSizes).toEqual([PRIMARY_SLICE_SIZE]);
    expect(progress).toEqual([
      [1, 4],
      [2, 4],
      [3, 4],
      [4, 4],
    ]);
    expect(mock.getCloseCalls()).toBe(1);
  });

  it('falls back to 64 KB slice size when 4 MB is rejected', async () => {
    const mock = makeDocApi({
      url: 'draft.docx',
      slices: [new Uint8Array([0x50, 0x4b, 0x05, 0x06])],
      rejectPrimarySlice: true,
    });

    const doc = await readActiveWordDocument(mock.docApi);
    expect(doc.bytes).toEqual(new Uint8Array([0x50, 0x4b, 0x05, 0x06]));
    expect(mock.requestedSliceSizes).toEqual([PRIMARY_SLICE_SIZE, FALLBACK_SLICE_SIZE]);
    expect(mock.getCloseCalls()).toBe(1);
  });

  it('always calls closeAsync() on mid-slice failure without masking the read error', async () => {
    const mock = makeDocApi({
      url: 'broken.docx',
      slices: [new Uint8Array([0x50, 0x4b]), new Uint8Array([0x03, 0x04])],
      failSliceAt: 1,
      failClose: true,
    });

    await expect(readActiveWordDocument(mock.docApi)).rejects.toThrow(/Slice 1 failed/);
    expect(mock.getCloseCalls()).toBe(1);
  });

  it('always calls closeAsync() when getSliceAsync throws synchronously', async () => {
    const mock = makeDocApi({
      url: 'crash.docx',
      slices: [new Uint8Array([0x50, 0x4b])],
      throwSliceAt: 0,
    });

    await expect(readActiveWordDocument(mock.docApi)).rejects.toThrow(/Sync slice crash at 0/);
    expect(mock.getCloseCalls()).toBe(1);
  });

  it('rejects empty 0-byte active documents and still calls closeAsync()', async () => {
    const mock = makeDocApi({ url: 'empty.docx', slices: [new Uint8Array(0)] });
    await expect(readActiveWordDocument(mock.docApi)).rejects.toThrow(/empty/i);
    expect(mock.getCloseCalls()).toBe(1);
  });
});

describe('openDocxInWord', () => {
  it('opens base64 docx natively via Word.run createDocument().open()', async () => {
    const created: string[] = [];
    const opened = vi.fn();
    const synced = vi.fn(async () => {});
    const wordApi: WordGlobal = {
      async run(batch) {
        return batch({
          application: {
            createDocument(b64) {
              created.push(b64);
              return { open: opened };
            },
          },
          sync: synced,
        });
      },
    };
    const fallback = vi.fn();
    const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);

    const outcome = await openDocxInWord(bytes, 'redline.docx', wordApi, fallback);

    expect(outcome).toBe('opened-in-word');
    expect(created).toEqual([Buffer.from(bytes).toString('base64')]);
    expect(opened).toHaveBeenCalledTimes(1);
    expect(synced).toHaveBeenCalledTimes(1);
    expect(fallback).not.toHaveBeenCalled();
  });

  it('falls back to browser download when Word.run is missing or createDocument throws', async () => {
    const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
    const fallback1 = vi.fn();
    expect(await openDocxInWord(bytes, 'out1.docx', undefined, fallback1)).toBe('downloaded');
    expect(fallback1).toHaveBeenCalledWith(bytes, 'out1.docx');

    const fallback2 = vi.fn();
    const brokenWord: WordGlobal = {
      async run() {
        throw new Error('ApiNotAvailable: createDocument');
      },
    };
    expect(await openDocxInWord(bytes, 'out2.docx', brokenWord, fallback2)).toBe('downloaded');
    expect(fallback2).toHaveBeenCalledWith(bytes, 'out2.docx');
  });
});

describe('createWordHostAdapter openDialog', () => {
  it('invokes onClosed exactly once on programmatic close even when DialogEventReceived does not fire', async () => {
    const { createWordHostAdapter } = await import('../../src/addin/word-host');
    const handlers = new Map<string, (arg: { message?: string; error?: number }) => void>();
    const rawClose = vi.fn();
    const prevWindow = (globalThis as { window?: unknown }).window;
    (globalThis as { window?: unknown }).window = { location: { href: 'https://useredline.dev/addin/' } };

    let capturedOpts: unknown;
    try {
      const adapter = createWordHostAdapter(
        {
          onReady: async () => ({ host: 'Word' }),
          EventType: {
            DialogMessageReceived: 'dialogMessageReceived',
            DialogEventReceived: 'dialogEventReceived',
            DialogParentMessageReceived: 'dialogParentMessageReceived',
          },
          context: {
            ui: {
              displayDialogAsync(_url, opts, cb) {
                capturedOpts = opts;
                cb({
                  status: 'succeeded',
                  value: {
                    addEventHandler(eventType, handler) {
                      handlers.set(eventType, handler);
                    },
                    messageChild() {},
                    close: rawClose,
                  },
                });
              },
              messageParent() {},
            },
          },
        },
        undefined,
        vi.fn(),
        vi.fn(),
      );

      const handle = await adapter.openDialog('/addin/dialog#session=test-1');
      expect(capturedOpts).toEqual({ width: 85, height: 85, displayInIframe: true });
      const onClosed = vi.fn();
      handle.onClosed(onClosed);

      handle.close();
      // Even if Office fires DialogEventReceived afterwards (or close() is called twice), onClosed fires only once.
      handlers.get('dialogEventReceived')?.({ error: 12006 });
      handle.close();

      expect(rawClose).toHaveBeenCalledTimes(2);
      expect(onClosed).toHaveBeenCalledTimes(1);
    } finally {
      (globalThis as { window?: unknown }).window = prevWindow;
    }
  });
});
