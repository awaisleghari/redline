/**
 * Phase 1 Original Pages Dual Interactive Viewer + Unified Visual Diff Navigation.
 *
 * Renders actual uploaded PDF pages incrementally via PDF.js (`pdfjs-dist`) inside an
 * IntersectionObserver + `MAX_CACHED_CANVASES = 12` LRU cache, drawing percentage-locked
 * insertion (`#5585FF`), deletion (`#FF5A5C`), and toggleable Visual Pixel Diff (`#D97706`)
 * overlays, aligned page-by-page (`PageMatch[]`) or paired with a Word-side Change Strip in
 * Word-to-PDF comparisons.
 */
import type {
  DiffHunk,
  PageBox,
  PageMatch,
  PdfCompareOutput,
  VisualDiffBox,
} from '../producer/pdf-protocol';
import { pdfjs } from './pdf-raster';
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

export function defaultVisualDiffEnabled(pairKind: PairKind, visualCount: number): boolean {
  return pairKind === 'pdf-pdf' && visualCount > 0;
}

export function resolvePhase1Banner(input: {
  textChanges: number;
  visualCount: number;
  ocrPageCount: number;
}): string | undefined {
  const { textChanges, visualCount, ocrPageCount } = input;
  if (ocrPageCount === 0 && visualCount === 0) return undefined;
  const plural = (n: number, sing: string, plur = `${sing}s`): string => (n === 1 ? sing : plur);
  if (textChanges === 0 && visualCount > 0) {
    return `No text wording changed, but ${visualCount} non-text visual ${plural(visualCount, 'difference')} (such as signatures, stamps, or graphics) ${visualCount === 1 ? 'was' : 'were'} found on the pages.`;
  }
  if (ocrPageCount > 0 && visualCount > 0) {
    return `This comparison included scanned pages and ${visualCount} non-text visual ${plural(visualCount, 'difference')} (such as signatures, stamps, or graphics). Check Original Pages to inspect them directly on the document.`;
  }
  if (ocrPageCount > 0) {
    return `${ocrPageCount} scanned ${plural(ocrPageCount, 'page')} ${ocrPageCount === 1 ? 'was' : 'were'} read with offline OCR. Review Original Pages beside the redline to verify signatures or tightly packed figures directly on the scan.`;
  }
  return `${visualCount} non-text visual ${plural(visualCount, 'change')} (signatures, stamps, images, or redactions) ${visualCount === 1 ? 'was' : 'were'} found on the pages.`;
}

export function resolvePhase1ExportAvailability(opts: {
  hasChanges: boolean;
  visualCount: number;
  hasStaticDocx: boolean;
  hasFlowingPdf: boolean;
  changedPagesWithheld?: boolean;
  annotatedWithheld?: boolean;
}): Record<Phase1Format, ExportAvailabilityEntry> {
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
            reason:
              opts.visualCount > 0
                ? 'Not offered: no text wording changed (Use Annotated Original PDF for visual differences)'
                : 'Not offered: the redline has no changes',
          }
        : { enabled: true },
    'pdf-annotated':
      !opts.hasFlowingPdf || opts.annotatedWithheld
        ? { enabled: false, reason: 'Not offered: a check failed' }
        : { enabled: true },
  };
}

function allDiffHunks(diff: PdfCompareOutput): DiffHunk[] {
  const flat = [...diff.body_hunks, ...diff.footnote_hunks];
  if (flat.length > 0) return flat.filter((h) => h.op !== 'equal');
  return [
    ...diff.body_blocks.flatMap((b) => b.hunks),
    ...diff.footnote_blocks.flatMap((b) => b.hunks),
  ].filter((h) => h.op !== 'equal');
}

interface AnchoredHunk {
  hunk: DiffHunk;
  origPage?: number;
  modPage?: number;
  yPt: number;
  hasPdfCoords: boolean;
}

function collectAnchoredHunks(diff: PdfCompareOutput, pairKind: PairKind): AnchoredHunk[] {
  const blocks = [...diff.body_blocks, ...diff.footnote_blocks];
  if (blocks.length === 0) {
    return allDiffHunks(diff).map((h) => ({
      hunk: h,
      origPage: h.orig_boxes.find((b) => b.w > 0 || b.h > 0)?.page ?? h.orig_boxes[0]?.page,
      modPage: h.mod_boxes.find((b) => b.w > 0 || b.h > 0)?.page ?? h.mod_boxes[0]?.page,
      yPt: h.orig_boxes[0]?.y ?? h.mod_boxes[0]?.y ?? 0,
      hasPdfCoords: h.orig_boxes.some((b) => b.w > 0 || b.h > 0) || h.mod_boxes.some((b) => b.w > 0 || b.h > 0),
    }));
  }

  const out: AnchoredHunk[] = [];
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
          hunk: h,
          origPage: realOrig?.page ?? fallbackOrig?.page ?? lastOrigPage,
          modPage: realMod?.page ?? fallbackMod?.page ?? lastModPage,
          yPt: realOrig?.y ?? realMod?.y ?? fallbackOrig?.y ?? fallbackMod?.y ?? 0,
          hasPdfCoords,
        });
      } else {
        out.push({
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
        });
      }
    }

    if (pairKind === 'pdf-pdf' && visualDiffOn) {
      for (const vb of visualBoxes) {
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

export interface OriginalPagesViewConfig {
  host: HTMLElement;
  scrollContainer: HTMLElement;
  pairKind: 'pdf-pdf' | 'word-pdf';
  targetSide: 'original' | 'modified';
  originalPdf?: Uint8Array;
  modifiedPdf?: Uint8Array;
  diff: PdfCompareOutput;
  visualBoxes: VisualDiffBox[];
  visualDiffOn: boolean;
  pagesShown: 'all' | 'changed';
  onActiveStopChange?: (stopNum: number) => void;
}

interface OverlaySpec {
  cls: 'rl-hl-ins' | 'rl-hl-del' | 'rl-hl-vis';
  rect: { x: number; y: number; w: number; h: number };
  stopId?: number;
}

interface WordStripEntry {
  kind: 'ins' | 'del' | 'mvf' | 'mvt';
  text: string;
  stopId?: number;
}

interface CachedCanvasEntry {
  canvas: HTMLCanvasElement;
  holder: HTMLElement;
}

type PdfDocHandle = Awaited<ReturnType<typeof pdfjs.getDocument>['promise']>;

export class OriginalPagesView {
  private readonly cfg: OriginalPagesViewConfig;
  private readonly cache: CanvasLruCache<string, CachedCanvasEntry>;
  private readonly observer: IntersectionObserver | null;
  private readonly rowElements: HTMLElement[] = [];
  private readonly pendingRenders = new Map<string, Promise<void>>();
  private origDoc: PdfDocHandle | null = null;
  private modDoc: PdfDocHandle | null = null;
  private origTask: ReturnType<typeof pdfjs.getDocument> | null = null;
  private modTask: ReturnType<typeof pdfjs.getDocument> | null = null;
  private plan: OriginalViewPlan;
  private pageSizesOrig = new Map<number, [number, number]>();
  private pageSizesMod = new Map<number, [number, number]>();
  private visualDiffOn: boolean;
  private pagesShown: 'all' | 'changed';
  private activeStop = 0;
  private destroyed = false;

  constructor(cfg: OriginalPagesViewConfig) {
    this.cfg = cfg;
    this.visualDiffOn = cfg.visualDiffOn;
    this.pagesShown = cfg.pagesShown;
    this.cache = new CanvasLruCache<string, CachedCanvasEntry>(MAX_CACHED_CANVASES, (_key, entry) => {
      entry.canvas.width = 0;
      entry.canvas.height = 0;
      entry.canvas.remove();
      entry.holder.dataset.rendered = '';
    });

    this.plan = buildOriginalViewPlan(cfg.diff, cfg.visualBoxes, cfg.pairKind, this.visualDiffOn);
    this.observer =
      typeof IntersectionObserver !== 'undefined'
        ? new IntersectionObserver(
            (entries) => {
              for (const ent of entries) {
                if (ent.isIntersecting) {
                  const tile = ent.target as HTMLElement;
                  const side = tile.dataset.side as 'orig' | 'mod' | undefined;
                  const pageNum = Number(tile.dataset.page);
                  if (side && pageNum >= 1) {
                    void this.renderTile(tile, side, pageNum);
                  }
                }
              }
            },
            { root: cfg.scrollContainer, rootMargin: '360px 0px' },
          )
        : null;

    this.buildDom();
    this.applyPagesFilter();
    void this.openPdfDocuments();
  }

  private async openPdfDocuments(): Promise<void> {
    if (this.destroyed) return;
    const loadOne = async (
      bytes: Uint8Array,
      sizeMap: Map<number, [number, number]>,
      isOrig: boolean,
    ): Promise<void> => {
      const task = pdfjs.getDocument({ data: bytes.slice(), useWorkerFetch: false, verbosity: 0 });
      if (isOrig) this.origTask = task;
      else this.modTask = task;
      const doc = await task.promise;
      if (this.destroyed) {
        await task.destroy();
        return;
      }
      if (isOrig) this.origDoc = doc;
      else this.modDoc = doc;

      for (let p = 1; p <= doc.numPages; p++) {
        const page = await doc.getPage(p);
        const vp = page.getViewport({ scale: 1 });
        sizeMap.set(p, [vp.width, vp.height]);
        page.cleanup();
      }
      if (!this.destroyed) {
        this.triggerVisibleRenders();
      }
    };

    try {
      await Promise.all([
        this.cfg.originalPdf ? loadOne(this.cfg.originalPdf, this.pageSizesOrig, true) : Promise.resolve(),
        this.cfg.modifiedPdf ? loadOne(this.cfg.modifiedPdf, this.pageSizesMod, false) : Promise.resolve(),
      ]);
    } catch {
      // Errors during teardown or aborted opens stay non-fatal here
    }
  }

  private triggerVisibleRenders(): void {
    const tiles = Array.from(this.cfg.host.querySelectorAll<HTMLElement>('.rl-pdf-pagebox[data-side]'));
    for (const tile of tiles) {
      if (tile.closest('[hidden]')) continue;
      const rect = tile.getBoundingClientRect();
      if (rect.height > 0 && rect.bottom >= -400 && rect.top <= window.innerHeight + 400) {
        const side = tile.dataset.side as 'orig' | 'mod';
        const pageNum = Number(tile.dataset.page);
        void this.renderTile(tile, side, pageNum);
      }
    }
  }

  private async renderTile(tile: HTMLElement, side: 'orig' | 'mod', pageNum: number): Promise<void> {
    if (this.destroyed || tile.dataset.rendered === '1') return;
    const key = `${side}:${pageNum}`;
    const existing = this.cache.get(key);
    if (existing && existing.holder === tile) return;

    const pending = this.pendingRenders.get(key);
    if (pending) return pending;

    const doc = side === 'orig' ? this.origDoc : this.modDoc;
    if (!doc || pageNum < 1 || pageNum > doc.numPages) return;

    const task = (async () => {
      try {
        const page = await doc.getPage(pageNum);
        if (this.destroyed) {
          page.cleanup();
          return;
        }
        const unitVp = page.getViewport({ scale: 1 });
        const sizeMap = side === 'orig' ? this.pageSizesOrig : this.pageSizesMod;
        sizeMap.set(pageNum, [unitVp.width, unitVp.height]);
        tile.style.aspectRatio = `${unitVp.width} / ${unitVp.height}`;

        const scale = Math.min(1.8, Math.max(1.2, 680 / Math.max(1, unitVp.width)));
        const vp = page.getViewport({ scale });
        const canvas = document.createElement('canvas');
        canvas.className = 'rl-pdf-canvas';
        canvas.width = Math.max(1, Math.round(vp.width));
        canvas.height = Math.max(1, Math.round(vp.height));
        const ctx = canvas.getContext('2d');
        if (ctx) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          await page.render({ canvas, canvasContext: ctx, viewport: vp }).promise;
        }
        page.cleanup();
        if (this.destroyed) {
          canvas.width = 0;
          canvas.height = 0;
          return;
        }

        const slot = tile.querySelector<HTMLElement>('.rl-pdf-canvasslot');
        slot?.replaceChildren(canvas);
        tile.dataset.rendered = '1';
        this.cache.set(key, { canvas, holder: tile });
      } catch {
        // Ignore canceled page render
      } finally {
        this.pendingRenders.delete(key);
      }
    })();

    this.pendingRenders.set(key, task);
    return task;
  }

  private collectOverlaysForSide(
    pairIdx: number,
    side: 'orig' | 'mod',
    pageNum: number,
  ): OverlaySpec[] {
    const out: OverlaySpec[] = [];
    const hunks = allDiffHunks(this.cfg.diff);
    const stopsForPair = this.plan.stops.filter((s) => s.pairIndex === pairIdx);

    for (const h of hunks) {
      const boxes: PageBox[] = side === 'orig' ? h.orig_boxes : h.mod_boxes;
      const cls: 'rl-hl-ins' | 'rl-hl-del' =
        h.op === 'insert' || h.op === 'move_to' ? 'rl-hl-ins' : 'rl-hl-del';
      for (const b of boxes) {
        if (b.page !== pageNum) continue;
        const matchedStop = stopsForPair.find(
          (s) =>
            s.kind === 'text' &&
            ((side === 'orig' && s.origPage === pageNum) || (side === 'mod' && s.modPage === pageNum)) &&
            Math.abs(s.yPt - b.y) < 12,
        );
        out.push({ cls, rect: b, stopId: matchedStop?.id });
      }
    }

    if (this.cfg.pairKind === 'pdf-pdf' && this.visualDiffOn) {
      for (const vb of this.cfg.visualBoxes) {
        const vbPage = side === 'orig' ? vb.orig_page : vb.mod_page;
        if (vbPage !== pageNum) continue;
        const matchedStop = stopsForPair.find(
          (s) => s.kind === 'visual' && Math.abs(s.yPt - vb.bbox.y) < 12,
        );
        out.push({ cls: 'rl-hl-vis', rect: vb.bbox, stopId: matchedStop?.id });
      }
    }

    return out;
  }

  private collectWordStripEntries(pm: PageMatch, pairIdx: number): WordStripEntry[] {
    if (this.cfg.pairKind !== 'word-pdf') return [];
    const pdfPage = this.cfg.targetSide === 'modified' ? pm.mod_page : pm.orig_page;
    if (!pdfPage) return [];
    const stopsForPair = this.plan.stops.filter((s) => s.pairIndex === pairIdx);
    const entries: WordStripEntry[] = [];
    for (const item of collectAnchoredHunks(this.cfg.diff, 'word-pdf')) {
      const anchoredPage = this.cfg.targetSide === 'modified' ? item.modPage : item.origPage;
      if (anchoredPage !== pdfPage) continue;
      const h = item.hunk;
      const kind =
        h.op === 'insert'
          ? 'ins'
          : h.op === 'delete'
            ? 'del'
            : h.op === 'move_from'
              ? 'mvf'
              : 'mvt';
      const st = stopsForPair.find((s) => s.label === h.text.slice(0, 48));
      entries.push({ kind, text: h.text, stopId: st?.id });
    }
    return entries;
  }

  private createPageTile(
    pairIdx: number,
    side: 'orig' | 'mod',
    pageNum: number | null | undefined,
    missingCopy: string,
  ): HTMLElement {
    const tile = document.createElement('div');
    tile.className = 'rl-pdf-tile';

    const cap = document.createElement('div');
    cap.className = 'rl-pdf-caption';
    cap.textContent = pageNum ? `${side === 'orig' ? 'Original' : 'Modified'} · page ${pageNum}` : (side === 'orig' ? 'Original' : 'Modified');
    tile.append(cap);

    if (!pageNum) {
      const blank = document.createElement('div');
      blank.className = 'rl-pdf-placeholder';
      blank.textContent = missingCopy;
      tile.append(blank);
      return tile;
    }

    const sizeMap = side === 'orig' ? this.pageSizesOrig : this.pageSizesMod;
    const [wPt, hPt] = sizeMap.get(pageNum) ?? [612, 792];
    const pageBox = document.createElement('div');
    pageBox.className = 'rl-pdf-pagebox';
    pageBox.dataset.side = side;
    pageBox.dataset.page = String(pageNum);
    pageBox.style.aspectRatio = `${wPt} / ${hPt}`;

    const canvasSlot = document.createElement('div');
    canvasSlot.className = 'rl-pdf-canvasslot';
    pageBox.append(canvasSlot);

    const overlayLayer = document.createElement('div');
    overlayLayer.className = 'rl-pdf-overlays';
    for (const ov of this.collectOverlaysForSide(pairIdx, side, pageNum)) {
      const box = document.createElement('div');
      box.className = `rl-hl ${ov.cls}`;
      if (ov.stopId) box.dataset.origStop = String(ov.stopId);
      box.style.left = `${Math.max(0, Math.min(99, (ov.rect.x / wPt) * 100)).toFixed(3)}%`;
      box.style.top = `${Math.max(0, Math.min(99, (ov.rect.y / hPt) * 100)).toFixed(3)}%`;
      box.style.width = `${Math.max(0.4, Math.min(100, (ov.rect.w / wPt) * 100)).toFixed(3)}%`;
      box.style.height = `${Math.max(0.4, Math.min(100, (ov.rect.h / hPt) * 100)).toFixed(3)}%`;
      if (ov.stopId) {
        box.addEventListener('click', () => {
          this.focusStop(ov.stopId!, false);
          this.cfg.onActiveStopChange?.(ov.stopId!);
        });
      }
      overlayLayer.append(box);
    }
    pageBox.append(overlayLayer);
    tile.append(pageBox);
    this.observer?.observe(pageBox);
    return tile;
  }

  private buildDom(): void {
    this.cache.clear();
    this.rowElements.length = 0;
    this.cfg.host.replaceChildren();

    const frag = document.createDocumentFragment();
    this.plan.pairs.forEach((pm, pairIdx) => {
      const row = document.createElement('div');
      row.className = 'rl-pdf-spread';
      row.dataset.pairIndex = String(pairIdx);

      if (this.cfg.pairKind === 'pdf-pdf') {
        row.append(
          this.createPageTile(pairIdx, 'orig', pm.orig_page, 'Page inserted here — not in original'),
        );
        row.append(
          this.createPageTile(pairIdx, 'mod', pm.mod_page, 'Page removed from modified'),
        );
      } else {
        const pdfSide: 'orig' | 'mod' = this.cfg.targetSide === 'modified' ? 'mod' : 'orig';
        const pdfPage = pdfSide === 'mod' ? pm.mod_page : pm.orig_page;
        row.append(
          this.createPageTile(pairIdx, pdfSide, pdfPage, 'No corresponding PDF page'),
        );

        const strip = document.createElement('div');
        strip.className = 'rl-word-strip';
        const stripTitle = document.createElement('div');
        stripTitle.className = 'rl-pdf-caption';
        stripTitle.textContent = 'Word version changes';
        strip.append(stripTitle);

        const items = this.collectWordStripEntries(pm, pairIdx);
        if (items.length === 0) {
          const none = document.createElement('p');
          none.className = 'rl-word-strip-empty';
          none.textContent = 'No Word-only edits anchored on this page.';
          strip.append(none);
        } else {
          for (const it of items) {
            const card = document.createElement('div');
            card.className = `rl-word-card rl-word-card-${it.kind}`;
            if (it.stopId) card.dataset.origStop = String(it.stopId);
            card.textContent = `${it.kind === 'ins' || it.kind === 'mvt' ? '+ ' : '− '}${it.text}`;
            strip.append(card);
          }
        }
        row.append(strip);
      }

      this.rowElements.push(row);
      frag.append(row);
    });

    this.cfg.host.append(frag);
    this.triggerVisibleRenders();
  }

  private applyPagesFilter(): void {
    for (const gap of Array.from(this.cfg.host.querySelectorAll('.rl-gap'))) {
      gap.remove();
    }
    const changedSet = new Set(this.plan.changedPairIndices);
    let hiddenFrom: number | undefined;
    let hiddenTo: number | undefined;
    const flushGap = (beforeEl?: HTMLElement): void => {
      if (hiddenFrom === undefined || hiddenTo === undefined) return;
      const gap = document.createElement('div');
      gap.className = 'rl-gap rl-orig-gap';
      gap.textContent =
        hiddenFrom === hiddenTo
          ? `Page ${hiddenFrom} has no marked changes`
          : hiddenTo === hiddenFrom + 1
            ? `Pages ${hiddenFrom} and ${hiddenTo} have no marked changes`
            : `Pages ${hiddenFrom} to ${hiddenTo} have no marked changes`;
      if (beforeEl) beforeEl.before(gap);
      else this.cfg.host.append(gap);
      hiddenFrom = undefined;
      hiddenTo = undefined;
    };

    this.rowElements.forEach((row, idx) => {
      const hide = this.pagesShown === 'changed' && !changedSet.has(idx);
      row.hidden = hide;
      if (hide) {
        const displayNum = idx + 1;
        if (hiddenFrom === undefined) hiddenFrom = displayNum;
        hiddenTo = displayNum;
      } else {
        flushGap(row);
      }
    });
    flushGap();
    this.triggerVisibleRenders();
  }

  setPagesShown(which: 'all' | 'changed'): void {
    if (this.pagesShown === which) return;
    this.pagesShown = which;
    this.applyPagesFilter();
  }

  setVisualDiffOn(on: boolean): void {
    if (this.visualDiffOn === on) return;
    this.visualDiffOn = on;
    this.plan = buildOriginalViewPlan(this.cfg.diff, this.cfg.visualBoxes, this.cfg.pairKind, on);
    this.buildDom();
    this.applyPagesFilter();
  }

  getStopsCount(): number {
    return this.plan.stops.length;
  }

  getPagesSummary(): { total: number; changed: number } {
    return { total: this.plan.pairs.length, changed: this.plan.changedPairIndices.length };
  }

  focusStop(stopNum: number, scroll = true): void {
    this.activeStop = stopNum;
    for (const old of Array.from(this.cfg.host.querySelectorAll('.rl-cur'))) {
      old.classList.remove('rl-cur');
    }
    const targets = Array.from(
      this.cfg.host.querySelectorAll<HTMLElement>(`[data-orig-stop="${stopNum}"]`),
    ).filter((el) => !el.closest('[hidden]'));

    for (const el of targets) {
      el.classList.add('rl-cur');
    }

    const stop = this.plan.stops[stopNum - 1];
    const row = stop ? this.rowElements[stop.pairIndex] : targets[0]?.closest<HTMLElement>('.rl-pdf-spread');
    if (row) {
      for (const box of Array.from(row.querySelectorAll<HTMLElement>('.rl-pdf-pagebox[data-side]'))) {
        const side = box.dataset.side as 'orig' | 'mod';
        const pageNum = Number(box.dataset.page);
        void this.renderTile(box, side, pageNum);
      }
    }

    if (scroll) {
      const anchor = targets[0] ?? row;
      anchor?.scrollIntoView({ block: 'center', behavior: 'auto' });
    }
  }

  focusPage(hint: { origPage?: number; modPage?: number }): void {
    const idx = this.plan.pairs.findIndex(
      (pm) =>
        (hint.modPage && pm.mod_page === hint.modPage) ||
        (hint.origPage && pm.orig_page === hint.origPage),
    );
    const targetIdx = idx >= 0 ? idx : this.plan.changedPairIndices[0] ?? 0;
    const stopForPair = this.plan.stops.find((s) => s.pairIndex === targetIdx);
    if (stopForPair) {
      this.focusStop(stopForPair.id, true);
      this.cfg.onActiveStopChange?.(stopForPair.id);
      return;
    }
    const row = this.rowElements[targetIdx];
    row?.scrollIntoView({ block: 'start', behavior: 'auto' });
    this.triggerVisibleRenders();
  }

  refresh(): void {
    this.triggerVisibleRenders();
    if (this.activeStop > 0) this.focusStop(this.activeStop, false);
  }

  destroy(): void {
    this.destroyed = true;
    this.observer?.disconnect();
    this.cache.clear();
    void this.origTask?.destroy().catch(() => undefined);
    void this.modTask?.destroy().catch(() => undefined);
    this.origTask = null;
    this.modTask = null;
    this.origDoc = null;
    this.modDoc = null;
    this.cfg.host.replaceChildren();
  }
}
