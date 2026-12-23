/**
 * Microsoft Outlook Add-In host adapter (Read mode & Compose mode).
 *
 * Read mode: inspects `mailbox.item.attachments`, classifies `.docx`/`.pdf` vs.
 * cloud-link/inline/legacy `.doc`/unsupported/oversized items, and reads raw
 * bytes via `getAttachmentContentAsync` using Redline's chunked Base64 decoder.
 *
 * Compose mode: attaches Checker-verified outputs straight onto the outgoing
 * draft via `addFileAttachmentFromBase64Async`, enforcing an 18 MB raw ceiling
 * (~24 MB Base64, safely below Outlook's 25 MB limit).
 */
import { MAX_FILE_BYTES, fileKindOf } from '../app/validate-meta';
import { base64ToBytes, bytesToBase64 } from './base64';
import type {
  DialogHandle,
  HostDocument,
  OfficeGlobal,
  OfficeHostAdapter,
  OfficeMailboxItem,
  OutlookAttachmentDetails,
  OutlookAttachmentSummary,
} from './office-types';

// 18 MB raw ≈ 24 MB Base64, leaving safe headroom under Outlook's 25 MB attachment ceiling.
export const OUTLOOK_MAX_ATTACH_BYTES = 18 * 1024 * 1024;

const CLOUD_LINK_MESSAGE =
  'OneDrive/SharePoint cloud link — download it to your device first, then drop it into Redline.';

export function detectOutlookMode(item: OfficeMailboxItem | undefined, explicitMode?: 'read' | 'compose'): 'read' | 'compose' {
  if (explicitMode) return explicitMode;
  return typeof item?.addFileAttachmentFromBase64Async === 'function' ? 'compose' : 'read';
}

export function classifyEmailAttachments(attachments: OutlookAttachmentDetails[] = []): OutlookAttachmentSummary[] {
  return attachments.map((att) => {
    const type = (att.attachmentType || '').toLowerCase();
    const lowerName = (att.name || '').toLowerCase();

    if (att.isInline) {
      return { id: att.id, name: att.name, size: att.size, status: 'inline', reason: 'Inline email image.' };
    }
    if (type === 'cloud') {
      return { id: att.id, name: att.name, size: att.size, status: 'cloud-link', reason: CLOUD_LINK_MESSAGE };
    }
    if (type !== 'file') {
      return {
        id: att.id,
        name: att.name,
        size: att.size,
        status: 'unsupported',
        reason: 'Not a downloadable file attachment.',
      };
    }
    if (lowerName.endsWith('.doc')) {
      return {
        id: att.id,
        name: att.name,
        size: att.size,
        status: 'unsupported',
        reason: 'Legacy Word format (.doc). Save as .docx first.',
      };
    }
    const kind = fileKindOf(att.name);
    if (!kind) {
      return {
        id: att.id,
        name: att.name,
        size: att.size,
        status: 'unsupported',
        reason: 'Only .docx and .pdf attachments can be compared.',
      };
    }
    if (att.size > MAX_FILE_BYTES) {
      return {
        id: att.id,
        name: att.name,
        size: att.size,
        status: 'oversized',
        reason: 'Larger than the 25 MB comparison limit.',
      };
    }
    return { id: att.id, name: att.name, size: att.size, kind, status: 'supported' };
  });
}

export function readOutlookAttachment(
  item: OfficeMailboxItem,
  attachment: OutlookAttachmentDetails,
): Promise<HostDocument> {
  if (attachment.isInline) {
    return Promise.reject(new Error(`"${attachment.name}" is an inline email image.`));
  }
  const type = (attachment.attachmentType || '').toLowerCase();
  if (type === 'cloud') {
    return Promise.reject(new Error(`"${attachment.name}" is a ${CLOUD_LINK_MESSAGE}`));
  }
  if (type !== 'file') {
    return Promise.reject(new Error(`"${attachment.name}" is not a downloadable file attachment.`));
  }
  const kind = fileKindOf(attachment.name);
  if (!kind) {
    return Promise.reject(new Error(`"${attachment.name}" is not a supported .docx or .pdf attachment.`));
  }
  if (attachment.size > MAX_FILE_BYTES) {
    return Promise.reject(new Error(`"${attachment.name}" is larger than the 25 MB comparison limit.`));
  }
  if (typeof item.getAttachmentContentAsync !== 'function') {
    return Promise.reject(new Error('This Outlook client cannot read email attachments directly.'));
  }

  return new Promise<HostDocument>((resolve, reject) => {
    try {
      item.getAttachmentContentAsync!(attachment.id, (result) => {
        if (result.status !== 'succeeded' || !result.value) {
          reject(new Error(result.error?.message || `Could not read "${attachment.name}" from Outlook.`));
          return;
        }
        const format = (result.value.format || '').toLowerCase();
        if (format === 'url') {
          reject(new Error(`"${attachment.name}" is a ${CLOUD_LINK_MESSAGE}`));
          return;
        }
        if (format !== 'base64') {
          reject(new Error(`Outlook returned "${attachment.name}" in an unsupported format (${result.value.format}).`));
          return;
        }
        try {
          const bytes = base64ToBytes(result.value.content || '');
          if (bytes.byteLength === 0) {
            reject(new Error(`"${attachment.name}" appears to be empty.`));
            return;
          }
          resolve({ name: attachment.name, bytes, kind });
        } catch (err) {
          reject(err instanceof Error ? err : new Error(String(err)));
        }
      });
    } catch (err) {
      reject(err instanceof Error ? err : new Error(String(err)));
    }
  });
}

export function attachFileToOutlookDraft(
  item: OfficeMailboxItem,
  bytes: Uint8Array,
  fileName: string,
): Promise<void> {
  if (bytes.byteLength === 0) {
    return Promise.reject(new Error('Cannot attach an empty file.'));
  }
  if (bytes.byteLength > OUTLOOK_MAX_ATTACH_BYTES) {
    return Promise.reject(
      new Error(
        `"${fileName}" exceeds Outlook's 18 MB direct-attach ceiling (about 24 MB encoded). Please download it instead and attach it manually.`,
      ),
    );
  }
  if (typeof item.addFileAttachmentFromBase64Async !== 'function') {
    return Promise.reject(new Error('Attaching files is only available when composing or replying to an email.'));
  }

  let base64: string;
  try {
    base64 = bytesToBase64(bytes);
  } catch (err) {
    return Promise.reject(err instanceof Error ? err : new Error(String(err)));
  }

  return new Promise<void>((resolve, reject) => {
    try {
      item.addFileAttachmentFromBase64Async!(base64, fileName, { isInline: false }, (result) => {
        if (result.status === 'succeeded') {
          resolve();
        } else {
          reject(new Error(result.error?.message || `Outlook could not attach "${fileName}".`));
        }
      });
    } catch (err) {
      reject(err instanceof Error ? err : new Error(String(err)));
    }
  });
}

function createOutlookDialogOpener(
  office: OfficeGlobal | undefined,
  popupDialogFallback: (url: string, options?: { width?: number; height?: number }) => Promise<DialogHandle>,
): (url: string, options?: { width?: number; height?: number }) => Promise<DialogHandle> {
  const uiApi = office?.context?.ui;
  return (url, options) => {
    if (!uiApi?.displayDialogAsync || !office) return popupDialogFallback(url, options);
    return new Promise<DialogHandle>((resolve, reject) => {
      let absoluteUrl: string;
      try {
        absoluteUrl = new URL(url, window.location.href).toString();
      } catch (err) {
        reject(err instanceof Error ? err : new Error(String(err)));
        return;
      }
      uiApi.displayDialogAsync(
        absoluteUrl,
        { width: options?.width ?? 85, height: options?.height ?? 85, displayInIframe: true },
        (result) => {
          if (result.status !== 'succeeded' || !result.value) {
            reject(new Error(result.error?.message || 'Could not open the Redline viewer dialog.'));
            return;
          }
          const dialog = result.value;
          const messageHandlers = new Set<(msg: string) => void>();
          const closeHandlers = new Set<() => void>();
          let closedNotified = false;
          const notifyClosed = (): void => {
            if (closedNotified) return;
            closedNotified = true;
            for (const fn of closeHandlers) fn();
            messageHandlers.clear();
            closeHandlers.clear();
          };
          const msgEvent = office.EventType?.DialogMessageReceived ?? 'dialogMessageReceived';
          const dialogEvent = office.EventType?.DialogEventReceived ?? 'dialogEventReceived';

          dialog.addEventHandler(msgEvent, (arg) => {
            if (typeof arg.message === 'string') {
              for (const fn of messageHandlers) fn(arg.message);
            }
          });
          dialog.addEventHandler(dialogEvent, () => notifyClosed());

          resolve({
            postMessage: (message) => dialog.messageChild(message),
            onMessage: (handler) => {
              messageHandlers.add(handler);
              return () => void messageHandlers.delete(handler);
            },
            onClosed: (handler) => {
              closeHandlers.add(handler);
              return () => void closeHandlers.delete(handler);
            },
            close: () => {
              try {
                dialog.close();
              } catch {
                // Ignore if already closed.
              }
              notifyClosed();
            },
          });
        },
      );
    });
  };
}

function readRawAttachmentList(item: OfficeMailboxItem | undefined): Promise<OutlookAttachmentDetails[]> {
  if (!item) return Promise.resolve([]);
  if (typeof item.getAttachmentsAsync === 'function') {
    return new Promise<OutlookAttachmentDetails[]>((resolve, reject) => {
      try {
        item.getAttachmentsAsync!((result) => {
          if (result.status === 'succeeded' && Array.isArray(result.value)) {
            resolve(result.value);
          } else {
            reject(new Error(result.error?.message || 'Could not list email attachments from Outlook.'));
          }
        });
      } catch (err) {
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    });
  }
  return Promise.resolve(item.attachments ?? []);
}

export function createOutlookHostAdapter(
  item: OfficeMailboxItem | undefined,
  office: OfficeGlobal | undefined,
  downloadFallback: (bytes: Uint8Array, fileName: string) => void,
  popupDialogFallback: (url: string, options?: { width?: number; height?: number }) => Promise<DialogHandle>,
  explicitMode?: 'read' | 'compose',
): OfficeHostAdapter {
  const mode = detectOutlookMode(item, explicitMode);
  return {
    kind: 'outlook',
    hostLabel: mode === 'compose' ? 'Microsoft Outlook (Compose)' : 'Microsoft Outlook',
    outlookMode: mode,
    listEmailAttachments: async () => classifyEmailAttachments(await readRawAttachmentList(item)),
    readEmailAttachment: async (attachmentId: string) => {
      if (!item) throw new Error('No email is currently open in Outlook.');
      const list = await readRawAttachmentList(item);
      const attachment = list.find((a) => a.id === attachmentId);
      if (!attachment) throw new Error('That attachment could not be found on the current email.');
      return readOutlookAttachment(item, attachment);
    },
    attachFileToEmail: async (bytes: Uint8Array, fileName: string) => {
      if (!item) throw new Error('No email draft is currently open in Outlook.');
      return attachFileToOutlookDraft(item, bytes, fileName);
    },
    openDocxInHost: async (bytes, fileName) => {
      downloadFallback(bytes, fileName);
      return 'downloaded';
    },
    openDialog: createOutlookDialogOpener(office, popupDialogFallback),
  };
}
