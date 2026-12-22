/**
 * Ephemeral, zero-persistence handoff channel between the Add-In Task Pane and
 * the full-width Viewer Dialog.
 *
 * Uses Office `messageChild` / `messageParent` when running inside Word, or a
 * single-use `BroadcastChannel` keyed by URL hash `#session=<uuid>` in browser
 * preview / Playwright mock mode. Never writes to localStorage, sessionStorage,
 * or IndexedDB.
 */
import type { ChangeCounts } from '../app/flow';
import type { PairKind } from '../app/validate-meta';
import type { CheckReport, OutputKind } from '../checker/report';
import type { PdfCompareOutput, VisualDiffBox } from '../producer/pdf-protocol';
import { base64ToBytes, bytesToBase64 } from './base64';
import type { AddinHostKind } from './office-types';

export interface DialogPdfCompareData {
  diff: PdfCompareOutput;
  visualBoxes: VisualDiffBox[];
  flowingPdf: Uint8Array;
  originalPdf?: Uint8Array;
  modifiedPdf?: Uint8Array;
  targetSide: 'original' | 'modified';
  ocrPageCount: number;
  bannerText?: string;
}

export interface DialogViewerPayload {
  pairKind: PairKind;
  hostKind: AddinHostKind;
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  trackedChangesIn?: 'original' | 'modified' | 'both';
  counts?: ChangeCounts;
  staticRedlineHtml?: string;
  staticRedlineDocx?: Uint8Array;
  trackedChangesDocx?: Uint8Array;
  modifiedDocxBytes?: Uint8Array;
  pdfCompare?: DialogPdfCompareData;
  reports: Partial<Record<OutputKind, CheckReport>>;
}

interface SerializedPdfCompareData {
  diff: PdfCompareOutput;
  visualBoxes: VisualDiffBox[];
  flowingPdf: string;
  originalPdf?: string;
  modifiedPdf?: string;
  targetSide: 'original' | 'modified';
  ocrPageCount: number;
  bannerText?: string;
}

interface SerializedDialogPayload {
  pairKind: PairKind;
  hostKind: AddinHostKind;
  originalName: string;
  modifiedName: string;
  comparedAt: string;
  trackedChangesIn?: 'original' | 'modified' | 'both';
  counts?: ChangeCounts;
  staticRedlineHtml?: string;
  staticRedlineDocx?: string;
  trackedChangesDocx?: string;
  modifiedDocxBytes?: string;
  pdfCompare?: SerializedPdfCompareData;
  reports: Partial<Record<OutputKind, CheckReport>>;
}

export type DialogEnvelope =
  | { type: 'ready'; sessionId: string }
  | { type: 'chunk'; sessionId: string; index: number; total: number; data: string }
  | { type: 'ack'; sessionId: string }
  | { type: 'open-in-word'; sessionId: string; format: 'static' | 'tracked' }
  | { type: 'open-in-word-result'; sessionId: string; format: 'static' | 'tracked'; outcome: 'opened-in-word' | 'downloaded' | 'error'; message?: string };

const MAX_CHUNKS = 2_048;

export const createDialogBroadcastChannelName = (sessionId: string): string => `redline-addin-dialog:${sessionId}`;

export function parseDialogSessionFromHash(hash: string): string | undefined {
  if (!hash) return undefined;
  const raw = hash.startsWith('#') ? hash.slice(1) : hash;
  const params = new URLSearchParams(raw);
  const value = params.get('session')?.trim();
  return value ? value : undefined;
}

export function serializeDialogPayload(payload: DialogViewerPayload): string {
  const wire: SerializedDialogPayload = {
    pairKind: payload.pairKind,
    hostKind: payload.hostKind,
    originalName: payload.originalName,
    modifiedName: payload.modifiedName,
    comparedAt: payload.comparedAt,
    trackedChangesIn: payload.trackedChangesIn,
    counts: payload.counts,
    staticRedlineHtml: payload.staticRedlineHtml,
    staticRedlineDocx: payload.staticRedlineDocx ? bytesToBase64(payload.staticRedlineDocx) : undefined,
    trackedChangesDocx: payload.trackedChangesDocx ? bytesToBase64(payload.trackedChangesDocx) : undefined,
    modifiedDocxBytes: payload.modifiedDocxBytes ? bytesToBase64(payload.modifiedDocxBytes) : undefined,
    pdfCompare: payload.pdfCompare
      ? {
          diff: payload.pdfCompare.diff,
          visualBoxes: payload.pdfCompare.visualBoxes,
          flowingPdf: bytesToBase64(payload.pdfCompare.flowingPdf),
          originalPdf: payload.pdfCompare.originalPdf ? bytesToBase64(payload.pdfCompare.originalPdf) : undefined,
          modifiedPdf: payload.pdfCompare.modifiedPdf ? bytesToBase64(payload.pdfCompare.modifiedPdf) : undefined,
          targetSide: payload.pdfCompare.targetSide,
          ocrPageCount: payload.pdfCompare.ocrPageCount,
          bannerText: payload.pdfCompare.bannerText,
        }
      : undefined,
    reports: payload.reports,
  };
  return JSON.stringify(wire);
}

export function deserializeDialogPayload(raw: string): DialogViewerPayload {
  const wire = JSON.parse(raw) as SerializedDialogPayload;
  return {
    pairKind: wire.pairKind,
    hostKind: wire.hostKind,
    originalName: wire.originalName,
    modifiedName: wire.modifiedName,
    comparedAt: wire.comparedAt,
    trackedChangesIn: wire.trackedChangesIn,
    counts: wire.counts,
    staticRedlineHtml: wire.staticRedlineHtml,
    staticRedlineDocx: wire.staticRedlineDocx ? base64ToBytes(wire.staticRedlineDocx) : undefined,
    trackedChangesDocx: wire.trackedChangesDocx ? base64ToBytes(wire.trackedChangesDocx) : undefined,
    modifiedDocxBytes: wire.modifiedDocxBytes ? base64ToBytes(wire.modifiedDocxBytes) : undefined,
    pdfCompare: wire.pdfCompare
      ? {
          diff: wire.pdfCompare.diff,
          visualBoxes: wire.pdfCompare.visualBoxes,
          flowingPdf: base64ToBytes(wire.pdfCompare.flowingPdf),
          originalPdf: wire.pdfCompare.originalPdf ? base64ToBytes(wire.pdfCompare.originalPdf) : undefined,
          modifiedPdf: wire.pdfCompare.modifiedPdf ? base64ToBytes(wire.pdfCompare.modifiedPdf) : undefined,
          targetSide: wire.pdfCompare.targetSide,
          ocrPageCount: wire.pdfCompare.ocrPageCount,
          bannerText: wire.pdfCompare.bannerText,
        }
      : undefined,
    reports: wire.reports ?? {},
  };
}

export function encodeDialogChunks(
  sessionId: string,
  payload: DialogViewerPayload,
  maxChunkChars = 256_000,
): string[] {
  const serialized = serializeDialogPayload(payload);
  const step = Math.max(1, maxChunkChars);
  const total = Math.max(1, Math.ceil(serialized.length / step));
  const messages: string[] = [];
  for (let index = 0; index < total; index++) {
    const start = index * step;
    const envelope: DialogEnvelope = {
      type: 'chunk',
      sessionId,
      index,
      total,
      data: serialized.slice(start, start + step),
    };
    messages.push(JSON.stringify(envelope));
  }
  return messages;
}

export function parseDialogEnvelope(raw: string): DialogEnvelope | undefined {
  try {
    const parsed = JSON.parse(raw) as Partial<DialogEnvelope>;
    if (!parsed || typeof parsed !== 'object' || typeof parsed.sessionId !== 'string' || typeof parsed.type !== 'string') {
      return undefined;
    }
    return parsed as DialogEnvelope;
  } catch {
    return undefined;
  }
}

export class DialogChunkAssembler {
  private readonly sessionId: string;
  private chunks: Array<string | undefined> = [];
  private received = 0;
  private expectedTotal: number | undefined;
  private completed = false;

  constructor(sessionId: string) {
    this.sessionId = sessionId;
  }

  accept(raw: string): DialogViewerPayload | undefined {
    if (this.completed) return undefined;
    const envelope = parseDialogEnvelope(raw);
    if (!envelope || envelope.type !== 'chunk' || envelope.sessionId !== this.sessionId) {
      return undefined;
    }
    const { index, total, data } = envelope;
    if (
      !Number.isInteger(index) ||
      !Number.isInteger(total) ||
      total < 1 ||
      total > MAX_CHUNKS ||
      index < 0 ||
      index >= total ||
      typeof data !== 'string'
    ) {
      return undefined;
    }
    if (this.expectedTotal === undefined) {
      this.expectedTotal = total;
      this.chunks = Array.from<string | undefined>({ length: total });
    } else if (this.expectedTotal !== total) {
      return undefined;
    }
    if (this.chunks[index] === undefined) {
      this.chunks[index] = data;
      this.received++;
    }
    if (this.received < this.expectedTotal) {
      return undefined;
    }

    const joined = this.chunks.join('');
    // Immediately release intermediate chunk strings from memory.
    this.chunks = [];
    this.received = 0;
    this.completed = true;
    return deserializeDialogPayload(joined);
  }

  clear(): void {
    this.chunks = [];
    this.received = 0;
    this.completed = true;
  }
}

export interface DialogChildTransport {
  send(envelope: DialogEnvelope): void;
  onMessage(handler: (raw: string) => void): () => void;
  close(): void;
}

export async function createDialogTransport(sessionId: string): Promise<DialogChildTransport> {
  const office = window.Office;
  if (office?.onReady) {
    let timer: number | undefined;
    try {
      const info = await Promise.race([
        office.onReady(),
        new Promise<null>((resolve) => {
          timer = window.setTimeout(() => resolve(null), 1500);
        }),
      ]);
      if (timer !== undefined) window.clearTimeout(timer);
      const ui = office.context?.ui;
      if (info?.host && ui?.messageParent && ui?.addHandlerAsync) {
        const handlers = new Set<(raw: string) => void>();
        const eventType = office.EventType?.DialogParentMessageReceived ?? 'dialogParentMessageReceived';
        await new Promise<void>((resolve) => {
          ui.addHandlerAsync!(
            eventType,
            (arg) => {
              if (typeof arg.message === 'string') {
                for (const fn of handlers) fn(arg.message);
              }
            },
            () => resolve(),
          );
        });
        return {
          send: (envelope) => ui.messageParent(JSON.stringify(envelope)),
          onMessage: (handler) => {
            handlers.add(handler);
            return () => void handlers.delete(handler);
          },
          close: () => {
            handlers.clear();
          },
        };
      }
    } catch {
      if (timer !== undefined) window.clearTimeout(timer);
    }
  }

  const channel = new BroadcastChannel(createDialogBroadcastChannelName(sessionId));
  const handlers = new Set<(raw: string) => void>();
  channel.onmessage = (event: MessageEvent<unknown>) => {
    if (typeof event.data === 'string') {
      for (const fn of handlers) fn(event.data);
    }
  };
  return {
    send: (envelope) => channel.postMessage(JSON.stringify(envelope)),
    onMessage: (handler) => {
      handlers.add(handler);
      return () => void handlers.delete(handler);
    },
    close: () => {
      handlers.clear();
      channel.close();
    },
  };
}
