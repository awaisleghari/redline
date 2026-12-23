import { describe, expect, it, vi } from 'vitest';
import { MAX_FILE_BYTES } from '../../src/app/validate-meta';
import type { OfficeMailboxItem, OutlookAttachmentDetails } from '../../src/addin/office-types';
import {
  attachFileToOutlookDraft,
  classifyEmailAttachments,
  createOutlookHostAdapter,
  detectOutlookMode,
  OUTLOOK_MAX_ATTACH_BYTES,
  readOutlookAttachment,
} from '../../src/addin/outlook-host';

describe('detectOutlookMode', () => {
  it('returns compose when addFileAttachmentFromBase64Async is available, else read', () => {
    expect(detectOutlookMode(undefined)).toBe('read');
    expect(detectOutlookMode({ attachments: [] })).toBe('read');
    expect(
      detectOutlookMode({
        addFileAttachmentFromBase64Async: vi.fn(),
      }),
    ).toBe('compose');
  });
});

describe('classifyEmailAttachments', () => {
  it('classifies supported .docx/.pdf, cloud links, inline images, legacy .doc, unsupported, and oversized attachments', () => {
    const list: OutlookAttachmentDetails[] = [
      { id: '1', name: 'Draft v1.docx', size: 120_000, attachmentType: 'file' },
      { id: '2', name: 'Execution.PDF', size: 400_000, attachmentType: 'file' },
      { id: '3', name: 'SharedLink.docx', size: 0, attachmentType: 'cloud' },
      { id: '4', name: 'logo.png', size: 5_000, attachmentType: 'file', isInline: true },
      { id: '5', name: 'Legacy.doc', size: 50_000, attachmentType: 'file' },
      { id: '6', name: 'Spreadsheet.xlsx', size: 80_000, attachmentType: 'file' },
      { id: '7', name: 'Huge.pdf', size: 26 * 1024 * 1024, attachmentType: 'file' },
      { id: '8', name: 'Attached Email', size: 2_000, attachmentType: 'item' },
    ];

    const classified = classifyEmailAttachments(list);
    expect(classified.map((c) => [c.id, c.status, c.kind])).toEqual([
      ['1', 'supported', 'docx'],
      ['2', 'supported', 'pdf'],
      ['3', 'cloud-link', undefined],
      ['4', 'inline', undefined],
      ['5', 'unsupported', undefined],
      ['6', 'unsupported', undefined],
      ['7', 'oversized', undefined],
      ['8', 'unsupported', undefined],
    ]);
    expect(classified[2]?.reason).toMatch(/OneDrive|SharePoint|download/i);
    expect(classified[4]?.reason).toMatch(/\.docx/i);
  });
});

describe('readOutlookAttachment', () => {
  it('decodes base64 attachment bytes cleanly into HostDocument', async () => {
    const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x14, 0x00]);
    const item: OfficeMailboxItem = {
      getAttachmentContentAsync(_id, cb) {
        cb({
          status: 'succeeded',
          value: { content: Buffer.from(bytes).toString('base64'), format: 'base64' },
        });
      },
    };
    const doc = await readOutlookAttachment(item, { id: 'a1', name: 'MSA.docx', size: bytes.byteLength, attachmentType: 'file' });
    expect(doc.name).toBe('MSA.docx');
    expect(doc.kind).toBe('docx');
    expect(doc.bytes).toEqual(bytes);
  });

  it('refuses cloud URL attachments with a plain-English error', async () => {
    const item: OfficeMailboxItem = {
      getAttachmentContentAsync(_id, cb) {
        cb({
          status: 'succeeded',
          value: { content: 'https://firm.sharepoint.com/shared.docx', format: 'url' },
        });
      },
    };
    await expect(
      readOutlookAttachment(item, { id: 'c1', name: 'Cloud.docx', size: 0, attachmentType: 'cloud' }),
    ).rejects.toThrow(/OneDrive|SharePoint|download/i);
  });

  it('refuses inline, non-file, oversized, unsupported, bad-format, and missing-API reads', async () => {
    const getAttachmentContentAsync = vi.fn((_id, cb) => {
      cb({ status: 'succeeded', value: { content: 'QUJD', format: 'eml' } });
    });
    const item: OfficeMailboxItem = { getAttachmentContentAsync };

    await expect(
      readOutlookAttachment(item, { id: 'i1', name: 'logo.docx', size: 100, attachmentType: 'file', isInline: true }),
    ).rejects.toThrow(/inline/i);
    await expect(
      readOutlookAttachment(item, { id: 'm1', name: 'mail.docx', size: 100, attachmentType: 'item' }),
    ).rejects.toThrow(/downloadable/i);
    await expect(
      readOutlookAttachment(item, { id: 'o1', name: 'big.pdf', size: MAX_FILE_BYTES + 1, attachmentType: 'file' }),
    ).rejects.toThrow(/25 MB/i);
    await expect(
      readOutlookAttachment(item, { id: 'u1', name: 'sheet.xlsx', size: 100, attachmentType: 'file' }),
    ).rejects.toThrow(/supported/i);
    await expect(
      readOutlookAttachment(item, { id: 'b1', name: 'bad.docx', size: 100, attachmentType: 'file' }),
    ).rejects.toThrow(/unsupported format/i);
    await expect(
      readOutlookAttachment({}, { id: 'n1', name: 'ok.docx', size: 100, attachmentType: 'file' }),
    ).rejects.toThrow(/cannot read/i);
  });

  it('refuses empty attachment payloads and host errors', async () => {
    const emptyItem: OfficeMailboxItem = {
      getAttachmentContentAsync(_id, cb) {
        cb({ status: 'succeeded', value: { content: '', format: 'base64' } });
      },
    };
    await expect(
      readOutlookAttachment(emptyItem, { id: 'e1', name: 'Empty.docx', size: 0, attachmentType: 'file' }),
    ).rejects.toThrow(/empty/i);

    const failItem: OfficeMailboxItem = {
      getAttachmentContentAsync(_id, cb) {
        cb({ status: 'failed', value: { content: '', format: '' }, error: { message: 'Host timeout' } });
      },
    };
    await expect(
      readOutlookAttachment(failItem, { id: 'f1', name: 'Fail.pdf', size: 10, attachmentType: 'file' }),
    ).rejects.toThrow(/Host timeout/);
  });
});

describe('attachFileToOutlookDraft', () => {
  it('encodes bytes to base64 and calls addFileAttachmentFromBase64Async', async () => {
    const attached: Array<{ b64: string; name: string; opts: { isInline?: boolean } }> = [];
    const item: OfficeMailboxItem = {
      addFileAttachmentFromBase64Async(base64, name, options, cb) {
        attached.push({ b64: base64, name, opts: options });
        cb({ status: 'succeeded', value: 'att-123' });
      },
    };
    const bytes = new Uint8Array([0x50, 0x4b, 0x05, 0x06]);
    await attachFileToOutlookDraft(item, bytes, 'redline-static.docx');

    expect(attached).toEqual([
      { b64: Buffer.from(bytes).toString('base64'), name: 'redline-static.docx', opts: { isInline: false } },
    ]);
  });

  it('rejects empty payloads, files over 18 MB raw limit, host failures, and missing compose API', async () => {
    const item: OfficeMailboxItem = {
      addFileAttachmentFromBase64Async: vi.fn((_b64, _name, _opts, cb) => {
        cb({ status: 'failed', value: '', error: { message: 'Draft locked' } });
      }),
    };
    await expect(attachFileToOutlookDraft(item, new Uint8Array(0), 'empty.docx')).rejects.toThrow(/empty/i);

    const huge = new Uint8Array(OUTLOOK_MAX_ATTACH_BYTES + 1);
    await expect(attachFileToOutlookDraft(item, huge, 'huge.pdf')).rejects.toThrow(/18 MB/);
    expect(item.addFileAttachmentFromBase64Async).not.toHaveBeenCalled();

    await expect(attachFileToOutlookDraft(item, new Uint8Array([1, 2, 3]), 'a.docx')).rejects.toThrow(/Draft locked/);
    await expect(attachFileToOutlookDraft({}, new Uint8Array([1, 2, 3]), 'a.docx')).rejects.toThrow(/compose|reply/i);
  });
});

describe('createOutlookHostAdapter', () => {
  it('uses getAttachmentsAsync in Compose mode when item.attachments is absent', async () => {
    const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);
    const composeItem: OfficeMailboxItem = {
      getAttachmentsAsync(cb) {
        cb({
          status: 'succeeded',
          value: [{ id: 'c-1', name: 'Draft.docx', size: bytes.byteLength, attachmentType: 'file' }],
        });
      },
      getAttachmentContentAsync(_id, cb) {
        cb({ status: 'succeeded', value: { content: Buffer.from(bytes).toString('base64'), format: 'base64' } });
      },
      addFileAttachmentFromBase64Async(_b64, _name, _opts, cb) {
        cb({ status: 'succeeded', value: 'att-new' });
      },
    };
    const adapter = createOutlookHostAdapter(composeItem, undefined, vi.fn(), vi.fn());
    expect(adapter.outlookMode).toBe('compose');
    const list = await adapter.listEmailAttachments!();
    expect(list).toEqual([{ id: 'c-1', name: 'Draft.docx', size: bytes.byteLength, kind: 'docx', status: 'supported' }]);
    const doc = await adapter.readEmailAttachment!('c-1');
    expect(doc.bytes).toEqual(bytes);
  });

  it('falls back to synchronous item.attachments in Read mode', async () => {
    const readItem: OfficeMailboxItem = {
      attachments: [{ id: 'r-1', name: 'Signed.pdf', size: 1024, attachmentType: 'file' }],
    };
    const adapter = createOutlookHostAdapter(readItem, undefined, vi.fn(), vi.fn());
    expect(adapter.outlookMode).toBe('read');
    const list = await adapter.listEmailAttachments!();
    expect(list).toEqual([{ id: 'r-1', name: 'Signed.pdf', size: 1024, kind: 'pdf', status: 'supported' }]);
  });

  it('opens viewer dialog inline with displayInIframe: true', async () => {
    const prevWindow = (globalThis as { window?: unknown }).window;
    (globalThis as { window?: unknown }).window = { location: { href: 'https://useredline.dev/addin/' } };
    let capturedOpts: unknown;
    try {
      const adapter = createOutlookHostAdapter(
        { attachments: [] },
        {
          onReady: async () => ({ host: 'Outlook' }),
          context: {
            ui: {
              displayDialogAsync(_url, opts, cb) {
                capturedOpts = opts;
                cb({
                  status: 'succeeded',
                  value: {
                    addEventHandler() {},
                    messageChild() {},
                    close() {},
                  },
                });
              },
              messageParent() {},
            },
          },
        },
        vi.fn(),
        vi.fn(),
      );

      await adapter.openDialog('/addin/dialog#session=test-outlook-1');
      expect(capturedOpts).toEqual({ width: 85, height: 85, displayInIframe: true });
    } finally {
      (globalThis as { window?: unknown }).window = prevWindow;
    }
  });
});
