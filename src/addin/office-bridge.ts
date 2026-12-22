/**
 * Host-agnostic Office.js bridge.
 *
 * Detects the active host in priority order:
 * 1. `window.__REDLINE_MOCK_OFFICE__` (Playwright / local test harness)
 * 2. Real `window.Office.onReady()` (bounded by a timeout so an offline CDN never hangs the UI)
 * 3. Standalone Browser Preview mode (uses BroadcastChannel popup dialogs and blob downloads)
 */
import { createDialogBroadcastChannelName, parseDialogSessionFromHash } from './dialog-channel';
import type { AddinHostKind, DialogHandle, HostDocument, OfficeHostAdapter } from './office-types';
import { createOutlookHostAdapter } from './outlook-host';
import { createWordHostAdapter, openDocxInWord, readActiveWordDocument } from './word-host';

export type { AddinHostKind, DialogHandle, HostDocument, OfficeHostAdapter };

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

export function browserDownload(bytes: Uint8Array, mime: string, fileName: string): void {
  const blob = new Blob([bytes.slice().buffer], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.style.display = 'none';
  document.body.append(a);
  a.click();
  a.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 10_000);
}

const downloadDocx = (bytes: Uint8Array, fileName: string): void => browserDownload(bytes, DOCX_MIME, fileName);

function openPopupDialog(url: string, options?: { width?: number; height?: number }): Promise<DialogHandle> {
  const absoluteUrl = new URL(url, window.location.href);
  const sessionId = parseDialogSessionFromHash(absoluteUrl.hash);
  if (!sessionId) {
    return Promise.reject(new Error('Dialog URL is missing a session token.'));
  }

  const width = Math.max(720, Math.round(window.screen.availWidth * ((options?.width ?? 85) / 100)));
  const height = Math.max(540, Math.round(window.screen.availHeight * ((options?.height ?? 85) / 100)));
  const channel = new BroadcastChannel(createDialogBroadcastChannelName(sessionId));
  const popup = window.open(absoluteUrl.toString(), `redline-dialog-${sessionId}`, `width=${width},height=${height},resizable=yes,scrollbars=yes`);
  if (!popup) {
    channel.close();
    return Promise.reject(new Error('The browser blocked the viewer window. Please allow pop-ups for this site and try again.'));
  }

  const messageHandlers = new Set<(msg: string) => void>();
  const closeHandlers = new Set<() => void>();
  let closedNotified = false;

  const notifyClosed = (): void => {
    if (closedNotified) return;
    closedNotified = true;
    window.clearInterval(pollTimer);
    channel.close();
    for (const fn of closeHandlers) fn();
  };

  channel.onmessage = (event: MessageEvent<unknown>) => {
    if (typeof event.data === 'string') {
      for (const fn of messageHandlers) fn(event.data);
    }
  };

  const pollTimer = window.setInterval(() => {
    if (popup.closed) notifyClosed();
  }, 500);

  return Promise.resolve({
    postMessage: (message) => channel.postMessage(message),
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
        popup.close();
      } catch {
        // Ignore cross-origin/already-closed errors.
      }
      notifyClosed();
    },
  });
}

function createStandaloneAdapter(): OfficeHostAdapter {
  return {
    kind: 'standalone',
    hostLabel: 'Browser Preview',
    openDocxInHost: async (bytes, fileName) => {
      downloadDocx(bytes, fileName);
      return 'downloaded';
    },
    openDialog: (url, options) => openPopupDialog(url, options),
  };
}

export async function detectOfficeHost(timeoutMs = 1500): Promise<OfficeHostAdapter> {
  const mock = window.__REDLINE_MOCK_OFFICE__;
  if (mock) {
    if (mock.host === 'word') {
      return {
        kind: 'word',
        hostLabel: 'Microsoft Word',
        readActiveDocument: mock.documentApi
          ? (onProgress) => readActiveWordDocument(mock.documentApi!, onProgress)
          : undefined,
        openDocxInHost: (bytes, fileName) => openDocxInWord(bytes, fileName, mock.wordApi, downloadDocx),
        openDialog: (url, options) => openPopupDialog(url, options),
      };
    }
    if (mock.host === 'outlook') {
      return createOutlookHostAdapter(mock.mailboxItem, undefined, downloadDocx, openPopupDialog, mock.outlookMode);
    }
    return createStandaloneAdapter();
  }

  const office = window.Office;
  if (!office?.onReady) {
    return createStandaloneAdapter();
  }

  let timer: number | undefined;
  try {
    const info = await Promise.race([
      office.onReady(),
      new Promise<null>((resolve) => {
        timer = window.setTimeout(() => resolve(null), timeoutMs);
      }),
    ]);
    if (timer !== undefined) window.clearTimeout(timer);
    const hostName = info?.host?.toLowerCase();
    if (hostName === 'word') {
      return createWordHostAdapter(office, window.Word, downloadDocx, openPopupDialog);
    }
    if (hostName === 'outlook') {
      return createOutlookHostAdapter(office.context?.mailbox?.item, office, downloadDocx, openPopupDialog);
    }
  } catch {
    if (timer !== undefined) window.clearTimeout(timer);
  }

  return createStandaloneAdapter();
}
