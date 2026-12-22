/**
 * Minimal Office.js and Word.js type definitions for Redline's Add-In adapter layer.
 * Avoids adding external `@types/office-js` dependencies to package.json.
 */

export type OfficeAsyncStatus = 'succeeded' | 'failed';

export interface OfficeAsyncResult<T> {
  status: OfficeAsyncStatus;
  value: T;
  error?: {
    code?: number;
    name?: string;
    message?: string;
  };
}

export interface OfficeSlice {
  index: number;
  size: number;
  data: Uint8Array | ArrayBuffer | number[] | string;
}

export interface OfficeFileHandle {
  sliceCount: number;
  size: number;
  getSliceAsync(sliceIndex: number, callback: (result: OfficeAsyncResult<OfficeSlice>) => void): void;
  closeAsync(callback: (result: OfficeAsyncResult<void>) => void): void;
}

export interface OfficeDocumentApi {
  url?: string;
  getFileAsync(
    fileType: string,
    options: { sliceSize?: number },
    callback: (result: OfficeAsyncResult<OfficeFileHandle>) => void,
  ): void;
}

export interface OfficeDialogHandle {
  addEventHandler(
    eventType: string,
    handler: (arg: { message?: string; error?: number }) => void,
  ): void;
  messageChild(message: string): void;
  close(): void;
}

export interface OfficeUiApi {
  displayDialogAsync(
    startAddress: string,
    options: { height?: number; width?: number; displayInIframe?: boolean },
    callback: (result: OfficeAsyncResult<OfficeDialogHandle>) => void,
  ): void;
  messageParent(message: string): void;
  addHandlerAsync?(
    eventType: string,
    handler: (arg: { message?: string }) => void,
    callback?: (result: OfficeAsyncResult<void>) => void,
  ): void;
}

export interface OfficeGlobal {
  FileType?: {
    Compressed: string;
  };
  AsyncResultStatus?: {
    Succeeded: OfficeAsyncStatus;
    Failed: OfficeAsyncStatus;
  };
  EventType?: {
    DialogMessageReceived: string;
    DialogEventReceived: string;
    DialogParentMessageReceived: string;
  };
  onReady(): Promise<{ host?: string | null; platform?: string | null }>;
  context?: {
    document?: OfficeDocumentApi;
    ui?: OfficeUiApi;
  };
}

export interface WordContext {
  application: {
    createDocument(base64File: string): { open(): void };
  };
  sync(): Promise<void>;
}

export interface WordGlobal {
  run<T>(batch: (context: WordContext) => Promise<T>): Promise<T>;
}

export type AddinHostKind = 'word' | 'outlook' | 'standalone';

export interface HostDocument {
  name: string;
  bytes: Uint8Array;
  kind: 'docx' | 'pdf';
}

export interface DialogHandle {
  postMessage(message: string): void;
  onMessage(handler: (message: string) => void): () => void;
  onClosed(handler: () => void): () => void;
  close(): void;
}

export interface OfficeHostAdapter {
  kind: AddinHostKind;
  hostLabel: string;
  readActiveDocument?(onProgress?: (done: number, total: number) => void): Promise<HostDocument>;
  openDocxInHost(bytes: Uint8Array, fileName: string): Promise<'opened-in-word' | 'downloaded'>;
  openDialog(url: string, options?: { width?: number; height?: number }): Promise<DialogHandle>;
}

/**
 * Injected on `window.__REDLINE_MOCK_OFFICE__` by Playwright E2E tests (or local dev harness)
 * to exercise full Word/Outlook workflows without installing Microsoft Office.
 */
export interface MockOfficeBridge {
  host: AddinHostKind;
  documentApi?: OfficeDocumentApi;
  wordApi?: WordGlobal;
  createdDocuments?: string[];
  closeAsyncCalls?: number;
}

declare global {
  interface Window {
    Office?: OfficeGlobal;
    Word?: WordGlobal;
    __REDLINE_MOCK_OFFICE__?: MockOfficeBridge;
  }
}
