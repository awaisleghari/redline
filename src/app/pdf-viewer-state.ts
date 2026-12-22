/**
 * Pure (zero-PDF.js) Dual Viewer planning, cache, banner, and export availability state.
 * Kept separate from `pdf-original-view.ts` so `src/main.ts` stays lightweight for
 * Word-to-Word comparisons while `pdfjs-dist` is lazy-loaded only when needed.
 */
import type {
  DiffHunk,
  PageBox,
  PageMatch,
  PdfCompareOutput,
  VisualDiffBox,
} from '../producer/pdf-protocol';
import type { PairKind } from './validate-meta';

export const MAX_CACHED_CANVASES = 12;

export class CanvasLruCache<K, V> {
  private readonly map = new Map<K, V>();
  private readonly maxEntries: number;
  private readonly onEvict?: (key: K, value: V) => void;

  constructor(maxEntries = MAX_CACHED_CANVASES, onEvict?: (key: K, value: V) => void) {
    this.maxEntries = Math.max(1, maxEntries);
    this.onEvict = onEvict;
  }

  get size(): number {
    return this.map.size;
  }

  has(key: K): boolean {
    return this.map.has(key);
  }

  get(key: K): V | undefined {
    const val = this.map.get(key);
    if (val === undefined) return undefined;
    this.map.delete(key);
    this.map.set(key, val);
    return val;
  }

  set(key: K, value: V): void {
    if (this.map.has(key)) {
      this.map.delete(key);
    }
    this.map.set(key, value);
    while (this.map.size > this.maxEntries) {
      const oldestKey = this.map.keys().next().value as K;
      const oldestVal = this.map.get(oldestKey)!;
      this.map.delete(oldestKey);
      this.onEvict?.(oldestKey, oldestVal);
    }
  }

  clear(): void {
    if (this.onEvict) {
      for (const [k, v] of this.map) {
        this.onEvict(k, v);
      }
    }
    this.map.clear();
  }
}

export interface OriginalStop {
  id: number;
  pairIndex: number;
  kind: 'text' | 'visual' | 'word-strip';
  origPage?: number;
  modPage?: number;
  yPt: number;
  label: string;
  hunkIndex?: number;
  visualIndex?: number;
}

export interface OriginalViewPlan {
  pairs: PageMatch[];
  changedPairIndices: number[];
  stops: OriginalStop[];
}

export interface ExportAvailabilityEntry {
  enabled: boolean;
  reason?: string;
}

export type Phase1Format = 'pdf' | 'pdf-changed' | 'pdf-annotated' | 'static';

export function defaultVisualDiffEnabled(_pairKind: PairKind, _visualCount: number): boolean {
  return false;
}

export function resolvePhase1Banner(input: {
  textChanges: number;
  visualCount: number;
  ocrPageCount: number;
}): string | undefined {
  const { ocrPageCount } = input;
  if (ocrPageCount === 0) return undefined;
  const plural = (n: number, sing: string, plur = `${sing}s`): string => (n === 1 ? sing : plur);
  return `${ocrPageCount} scanned ${plural(ocrPageCount, 'page was', 'pages were')} read with offline OCR. Open Original Pages to verify wording, numbers, or signatures directly on the scan.`;
}

export function resolvePhase1ExportAvailability(opts: {
  hasChanges: boolean;
  visualCount: number;
  hasStaticDocx: boolean;
  hasFlowingPdf: boolean;
  hasOcr?: boolean;
  changedPagesWithheld?: boolean;
  annotatedWithheld?: boolean;
}): Record<Phase1Format, ExportAvailabilityEntry> {
  const ocrEnabled = opts.hasOcr !== false;
  return {
    pdf: opts.hasFlowingPdf
      ? { enabled: true }
      : { enabled: false, reason: 'Not offered: a check failed' },
    static: opts.hasStaticDocx
      ? { enabled: true }
      : { enabled: false, reason: 'Not offered: a check failed' },
    'pdf-changed': !opts.hasFlowingPdf || !opts.hasStaticDocx || opts.changedPagesWithheld
      ? { enabled: false, reason: 'Not offered: a check failed' }
      : !opts.hasChanges
        ? {
            enabled: false,
            reason: 'Not offered: the redline has no changes',
          }
        : { enabled: true },
    'pdf-annotated': !ocrEnabled
      ? { enabled: false, reason: 'Only used for scanned/OCR PDFs' }
      : !opts.hasFlowingPdf || opts.annotatedWithheld
        ? { enabled: false, reason: 'Not offered: a check failed' }
        : { enabled: true },
  };
}

export function allDiffHunks(diff: PdfCompareOutput): DiffHunk[] {
  const flat = [...diff.body_hunks, ...diff.footnote_hunks];
  if (flat.length > 0) return flat.filter((h) => h.op !== 'equal');
  return [
    ...diff.body_blocks.flatMap((b) => b.hunks),
    ...diff.footnote_blocks.flatMap((b) => b.hunks),
  ].filter((h) => h.op !== 'equal');
}

export interface AnchoredHunk {
  hunkIndex: number;
  hunk: DiffHunk;
  origPage?: number;
  modPage?: number;
  yPt: number;
  hasPdfCoords: boolean;
}

export function collectAnchoredHunks(diff: PdfCompareOutput, pairKind: PairKind): AnchoredHunk[] {
  const blocks = [...diff.body_blocks, ...diff.footnote_blocks];
  if (blocks.length === 0) {
    return allDiffHunks(diff).map((h, hunkIndex) => ({
      hunkIndex,
      hunk: h,
      origPage: h.orig_boxes.find((b) => b.w > 0 || b.h > 0)?.page ?? h.orig_boxes[0]?.page,
      modPage: h.mod_boxes.find((b) => b.w > 0 || b.h > 0)?.page ?? h.mod_boxes[0]?.page,
      yPt: h.orig_boxes[0]?.y ?? h.mod_boxes[0]?.y ?? 0,
      hasPdfCoords:
        h.orig_boxes.some((b) => b.w > 0 || b.h > 0) || h.mod_boxes.some((b) => b.w > 0 || b.h > 0),
    }));
  }

  const out: AnchoredHunk[] = [];
  let hunkIndex = 0;
  let lastOrigPage = 1;
  let lastModPage = 1;
  for (const block of blocks) {
    let fallbackOrig: PageBox | undefined;
    let fallbackMod: PageBox | undefined;
    for (const h of block.hunks) {
      const ob = h.orig_boxes.find((b) => b.w > 0 || b.h > 0);
      const mb = h.mod_boxes.find((b) => b.w > 0 || b.h > 0);
      if (ob) lastOrigPage = ob.page;
      if (mb) lastModPage = mb.page;
      if (!fallbackOrig && ob) fallbackOrig = ob;
      if (!fallbackMod && mb) fallbackMod = mb;
    }

    for (const h of block.hunks) {
      if (h.op === 'equal') continue;
      const realOrig = h.orig_boxes.find((b) => b.w > 0 || b.h > 0);
      const realMod = h.mod_boxes.find((b) => b.w > 0 || b.h > 0);
      const hasPdfCoords = !!(realOrig || realMod);
      if (pairKind === 'word-pdf') {
        out.push({
          hunkIndex: hunkIndex++,
          hunk: h,
          origPage: realOrig?.page ?? fallbackOrig?.page ?? lastOrigPage,
          modPage: realMod?.page ?? fallbackMod?.page ?? lastModPage,
          yPt: realOrig?.y ?? realMod?.y ?? fallbackOrig?.y ?? fallbackMod?.y ?? 0,
          hasPdfCoords,
        });
      } else {
        out.push({
          hunkIndex: hunkIndex++,
          hunk: h,
          origPage: realOrig?.page ?? h.orig_boxes[0]?.page,
          modPage: realMod?.page ?? h.mod_boxes[0]?.page,
          yPt: realOrig?.y ?? realMod?.y ?? h.orig_boxes[0]?.y ?? h.mod_boxes[0]?.y ?? 0,
          hasPdfCoords,
        });
      }
    }
  }
  return out;
}

export function buildOriginalViewPlan(
  diff: PdfCompareOutput,
  visualBoxes: VisualDiffBox[],
  pairKind: PairKind,
  visualDiffOn: boolean,
): OriginalViewPlan {
  const pairs: PageMatch[] =
    diff.page_map.length > 0 ? diff.page_map : [{ orig_page: 1, mod_page: 1, kind: 'matched' }];

  const anchored = collectAnchoredHunks(diff, pairKind);
  const changedPairSet = new Set<number>();
  const rawStops: Omit<OriginalStop, 'id'>[] = [];

  for (let pairIdx = 0; pairIdx < pairs.length; pairIdx++) {
    const pm = pairs[pairIdx]!;
    const pairItems: Omit<OriginalStop, 'id'>[] = [];

    for (const item of anchored) {
      const h = item.hunk;
      const origMatch = pm.orig_page && item.origPage === pm.orig_page;
      const modMatch = pm.mod_page && item.modPage === pm.mod_page;
      if (origMatch || modMatch) {
        pairItems.push({
          pairIndex: pairIdx,
          kind: pairKind === 'word-pdf' && !item.hasPdfCoords ? 'word-strip' : 'text',
          origPage: origMatch ? pm.orig_page ?? undefined : undefined,
          modPage: modMatch ? pm.mod_page ?? undefined : undefined,
          yPt: item.yPt,
          label: h.text.slice(0, 48),
          hunkIndex: item.hunkIndex,
        });
      }
    }

    if (pairKind === 'pdf-pdf' && visualDiffOn) {
      for (let visualIndex = 0; visualIndex < visualBoxes.length; visualIndex++) {
        const vb = visualBoxes[visualIndex]!;
        const matchesPair =
          (pm.mod_page && vb.mod_page === pm.mod_page) ||
          (pm.orig_page && vb.orig_page === pm.orig_page);
        if (matchesPair) {
          pairItems.push({
            pairIndex: pairIdx,
            kind: 'visual',
            origPage: pm.orig_page ?? vb.orig_page,
            modPage: pm.mod_page ?? vb.mod_page,
            yPt: vb.bbox.y,
            label: 'Visual difference',
            visualIndex,
          });
        }
      }
    }

    if (pairItems.length > 0) {
      changedPairSet.add(pairIdx);
      pairItems.sort((a, b) => a.yPt - b.yPt);
      rawStops.push(...pairItems);
    }
  }

  return {
    pairs,
    changedPairIndices: [...changedPairSet].sort((a, b) => a - b),
    stops: rawStops.map((s, idx) => ({ ...s, id: idx + 1 })),
  };
}

/**
 * Which stop on the original pages shows which change of the flowing redline. The two number their stops separately:
 * the redline in reading order, the original pages from the top of each page down, and a change that runs over two
 * pages stops on both. Both name a stop by the words it holds and keep the order of the comparison, so the changes with
 * the same words are matched in that order. Where the two do not hold the same number of them, nothing is claimed.
 */
export function linkStops(
  flowing: ReadonlyArray<{ stop: number; label: string }>,
  original: ReadonlyArray<OriginalStop>,
): { toOriginal: Map<number, number>; toFlowing: Map<number, number> } {
  const toOriginal = new Map<number, number>();
  const toFlowing = new Map<number, number>();
  const hunksByLabel = new Map<string, Set<number>>();
  for (const stop of original) {
    if (stop.hunkIndex === undefined) continue;
    hunksByLabel.set(stop.label, (hunksByLabel.get(stop.label) ?? new Set()).add(stop.hunkIndex));
  }
  for (const [label, found] of hunksByLabel) {
    const hunks = [...found].sort((a, b) => a - b);
    const changes = flowing.filter((one) => one.label === label).sort((a, b) => a.stop - b.stop);
    if (changes.length !== hunks.length) continue;
    changes.forEach(({ stop: change }, i) => {
      for (const stop of original) {
        if (stop.hunkIndex !== hunks[i]) continue;
        toFlowing.set(stop.id, change);
        if (!toOriginal.has(change)) toOriginal.set(change, stop.id);
      }
    });
  }
  return { toOriginal, toFlowing };
}
