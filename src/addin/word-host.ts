/**
 * Microsoft Word Add-In host adapter.
 *
 * Handles two critical Office.js traps:
 * 1. `getFileAsync` lock leak: always reads `Compressed` slices (4 MB, falling back
 *    once to 64 KB) and ALWAYS awaits `file.closeAsync()` inside a `finally` block.
 * 2. Older Word builds lacking `application.createDocument`: falls back gracefully
 *    to browser download instead of throwing.
 */
import { base64ToBytes, bytesToBase64 } from './base64';
import type {
  DialogHandle,
  HostDocument,
  OfficeDocumentApi,
  OfficeFileHandle,
  OfficeGlobal,
  OfficeHostAdapter,
  OfficeSlice,
  WordGlobal,
} from './office-types';

export const PRIMARY_SLICE_SIZE = 4 * 1024 * 1024;
export const FALLBACK_SLICE_SIZE = 65_536;
const DEFAULT_WORD_FILENAME = 'Current Document.docx';

export function extractWordFileName(documentUrl?: string | null): string {
  if (!documentUrl || !documentUrl.trim()) return DEFAULT_WORD_FILENAME;
  const withoutQuery = documentUrl.trim().split(/[?#]/)[0] ?? '';
  const segments = withoutQuery.split(/[\\/]+/).filter(Boolean);
  const rawLast = segments[segments.length - 1];
  if (!rawLast) return DEFAULT_WORD_FILENAME;

  let decoded = rawLast;
  try {
    decoded = decodeURIComponent(rawLast);
  } catch {
    // Keep raw segment if percent-encoding is malformed.
  }
  const clean = decoded.trim();
  if (!clean) return DEFAULT_WORD_FILENAME;
  return clean.toLowerCase().endsWith('.docx') ? clean : `${clean}.docx`;
}

function getFileWithSliceSize(
  docApi: OfficeDocumentApi,
  fileType: string,
  sliceSize: number,
): Promise<{ ok: true; file: OfficeFileHandle } | { ok: false; message: string }> {
  return new Promise((resolve) => {
    try {
      docApi.getFileAsync(fileType, { sliceSize }, (result) => {
        if (result.status === 'succeeded' && result.value) {
          resolve({ ok: true, file: result.value });
        } else {
          resolve({
            ok: false,
            message: result.error?.message || `Word could not read the document (sliceSize ${sliceSize}).`,
          });
        }
      });
    } catch (error) {
      resolve({
        ok: false,
        message: error instanceof Error ? error.message : String(error),
      });
    }
  });
}

function getSlice(file: OfficeFileHandle, index: number): Promise<OfficeSlice> {
  return new Promise((resolve, reject) => {
    try {
      file.getSliceAsync(index, (result) => {
        if (result.status === 'succeeded' && result.value) {
          resolve(result.value);
        } else {
          reject(new Error(result.error?.message || `Could not read slice ${index + 1} from Word.`));
        }
      });
    } catch (error) {
      reject(error instanceof Error ? error : new Error(String(error)));
    }
  });
}

function closeFileQuietly(file: OfficeFileHandle): Promise<void> {
  return new Promise((resolve) => {
    try {
      file.closeAsync(() => resolve());
    } catch {
      resolve();
    }
  });
}

function normalizeSliceData(data: OfficeSlice['data']): Uint8Array {
  if (data instanceof Uint8Array) return data;
  if (data instanceof ArrayBuffer) return new Uint8Array(data);
  if (Array.isArray(data)) return Uint8Array.from(data);
  if (typeof data === 'string') return base64ToBytes(data);
  throw new Error('Word returned an unsupported document slice format.');
}

export async function readActiveWordDocument(
  docApi: OfficeDocumentApi,
  onProgress?: (done: number, total: number) => void,
  fileType = 'compressed',
): Promise<HostDocument> {
  let opened = await getFileWithSliceSize(docApi, fileType, PRIMARY_SLICE_SIZE);
  if (!opened.ok) {
    opened = await getFileWithSliceSize(docApi, fileType, FALLBACK_SLICE_SIZE);
  }
  if (!opened.ok) {
    throw new Error(`Could not read the active Word document: ${opened.message}`);
  }

  const file = opened.file;
  try {
    const count = file.sliceCount;
    if (!Number.isFinite(count) || count <= 0) {
      throw new Error('The active Word document appears to be empty.');
    }

    const chunks: Uint8Array[] = [];
    let totalBytes = 0;
    for (let i = 0; i < count; i++) {
      const slice = await getSlice(file, i);
      const chunk = normalizeSliceData(slice.data);
      chunks.push(chunk);
      totalBytes += chunk.byteLength;
      onProgress?.(i + 1, count);
    }

    if (totalBytes === 0) {
      throw new Error('The active Word document appears to be empty.');
    }

    const combined = new Uint8Array(totalBytes);
    let offset = 0;
    for (const chunk of chunks) {
      combined.set(chunk, offset);
      offset += chunk.byteLength;
    }

    return {
      name: extractWordFileName(docApi.url),
      bytes: combined,
      kind: 'docx',
    };
  } finally {
    await closeFileQuietly(file);
  }
}

export async function openDocxInWord(
  bytes: Uint8Array,
  fileName: string,
  wordApi: WordGlobal | undefined,
  downloadFallback: (bytes: Uint8Array, fileName: string) => void,
): Promise<'opened-in-word' | 'downloaded'> {
  if (typeof wordApi?.run === 'function') {
    try {
      const base64 = bytesToBase64(bytes);
      await wordApi.run(async (ctx) => {
        const doc = ctx.application.createDocument(base64);
        doc.open();
        await ctx.sync();
      });
      return 'opened-in-word';
    } catch {
      // Older Word clients or restricted hosts may reject createDocument; download cleanly instead.
    }
  }
  downloadFallback(bytes, fileName);
  return 'downloaded';
}

export function createWordHostAdapter(
  office: OfficeGlobal,
  wordApi: WordGlobal | undefined,
  downloadFallback: (bytes: Uint8Array, fileName: string) => void,
  popupDialogFallback: (url: string, options?: { width?: number; height?: number }) => Promise<DialogHandle>,
): OfficeHostAdapter {
  const docApi = office.context?.document;
  const fileType = office.FileType?.Compressed ?? 'compressed';
  const uiApi = office.context?.ui;

  return {
    kind: 'word',
    hostLabel: 'Microsoft Word',
    readActiveDocument: docApi
      ? (onProgress) => readActiveWordDocument(docApi, onProgress, fileType)
      : undefined,
    openDocxInHost: (bytes, fileName) => openDocxInWord(bytes, fileName, wordApi, downloadFallback),
    openDialog: (url, options) => {
      if (!uiApi?.displayDialogAsync) return popupDialogFallback(url, options);
      const absoluteUrl = new URL(url, window.location.href).toString();
      return new Promise<DialogHandle>((resolve, reject) => {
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
            dialog.addEventHandler(dialogEvent, () => {
              notifyClosed();
            });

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
                  // Ignore if Office already closed the dialog.
                }
                notifyClosed();
              },
            });
          },
        );
      });
    },
  };
}
