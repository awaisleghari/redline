/**
 * Phase 1 Original Pages Dual Interactive Viewer (shown for scanned / OCR PDF comparisons).
 *
 * Renders uploaded PDF pages incrementally via PDF.js (`pdfjs-dist`) inside an
 * IntersectionObserver + `MAX_CACHED_CANVASES = 12` LRU cache, drawing percentage-locked
 * insertion double-underlines, deletion strikethroughs/carets, aligned page-by-page (`PageMatch[]`).
 */
import type {
  PageBox,
  PdfCompareOutput,
  VisualDiffBox,
} from '../producer/pdf-protocol';
import { pdfjs } from './pdf-raster';
import {
  CanvasLruCache,
  MAX_CACHED_CANVASES,
  buildOriginalViewPlan,
  collectAnchoredHunks,
  defaultVisualDiffEnabled,
  resolvePhase1Banner,
  resolvePhase1ExportAvailability,
  type ExportAvailabilityEntry,
  type OriginalStop,
  type OriginalViewPlan,
  type Phase1Format,
} from './pdf-viewer-state';

export {
  CanvasLruCache,
  MAX_CACHED_CANVASES,
  buildOriginalViewPlan,
  collectAnchoredHunks,
  defaultVisualDiffEnabled,
  resolvePhase1Banner,
  resolvePhase1ExportAvailability,
  type ExportAvailabilityEntry,
  type OriginalStop,
  type OriginalViewPlan,
  type Phase1Format,
};

export type OriginalLayout = 'single' | 'dual';

export interface OriginalPagesViewConfig {
  host: HTMLElement;
  scrollContainer: HTMLElement;
  pairKind: 'pdf-pdf' | 'word-pdf';
  targetSide: 'original' | 'modified';
  originalPdf?: Uint8Array;
  modifiedPdf?: Uint8Array;
  diff: PdfCompareOutput;
  visualBoxes?: VisualDiffBox[];
  visualDiffOn?: boolean;
  pagesShown: 'all' | 'changed';
  layout?: OriginalLayout;
  zoom?: number;
  onActiveStopChange?: (stopNum: number) => void;
}

interface OverlaySpec {
  cls:
    | 'rl-hl-ins'
    | 'rl-hl-mvt'
    | 'rl-hl-del'
    | 'rl-hl-mvf'
    | 'rl-hl-del-caret'
    | 'rl-hl-mvf-caret';
  rect: { x: number; y: number; w: number; h: number };
  stopId?: number;
  title?: string;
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
  private pagesShown: 'all' | 'changed';
  private layout: OriginalLayout;
  private zoom: number;
  private lastRenderZoomTier = 1;
  private activeStop = 0;
  private domEpoch = 0;
  private destroyed = false;

  constructor(cfg: OriginalPagesViewConfig) {
    this.cfg = cfg;
    this.pagesShown = cfg.pagesShown;
    this.layout = cfg.layout ?? 'single';
    this.zoom = Math.max(0.5, Math.min(2.0, cfg.zoom ?? 1));
    this.lastRenderZoomTier = this.zoom > 1.25 ? 2 : 1;
    this.cfg.host.style.setProperty('--rl-orig-zoom', this.zoom.toFixed(3));
    this.cache = new CanvasLruCache<string, CachedCanvasEntry>(MAX_CACHED_CANVASES, (_key, entry) => {
      entry.canvas.width = 0;
      entry.canvas.height = 0;
      entry.canvas.remove();
      entry.holder.dataset.rendered = '';
    });

    this.plan = buildOriginalViewPlan(cfg.diff, [], cfg.pairKind, false);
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

  private applyTilePageSize(pageBox: HTMLElement, wPt: number, hPt: number): void {
    const safeW = Math.max(1, wPt);
    const safeH = Math.max(1, hPt);
    pageBox.style.aspectRatio = `${safeW} / ${safeH}`;
    for (const hl of Array.from(pageBox.querySelectorAll<HTMLElement>('.rl-hl[data-x-pt]'))) {
      const xPt = Number(hl.dataset.xPt);
      const yPt = Number(hl.dataset.yPt);
      const wBoxPt = Number(hl.dataset.wPt);
      const hBoxPt = Number(hl.dataset.hPt);
      hl.style.left = `${Math.max(0, Math.min(98.5, (xPt / safeW) * 100)).toFixed(3)}%`;
      hl.style.top = `${Math.max(0, Math.min(98.5, (yPt / safeH) * 100)).toFixed(3)}%`;
      const isCaret =
        hl.classList.contains('rl-hl-del-caret') || hl.classList.contains('rl-hl-mvf-caret');
      if (!isCaret) {
        hl.style.width = `${Math.max(0.4, Math.min(100, (wBoxPt / safeW) * 100)).toFixed(3)}%`;
      }
      hl.style.height = `${Math.max(0.8, Math.min(100, (hBoxPt / safeH) * 100)).toFixed(3)}%`;
    }
  }

  private syncPageSizes(side: 'orig' | 'mod'): void {
    const sizeMap = side === 'orig' ? this.pageSizesOrig : this.pageSizesMod;
    for (const pageBox of Array.from(
      this.cfg.host.querySelectorAll<HTMLElement>(`.rl-pdf-pagebox[data-side="${side}"]`),
    )) {
      const pageNum = Number(pageBox.dataset.page);
      const dims = sizeMap.get(pageNum);
      if (dims) {
        this.applyTilePageSize(pageBox, dims[0], dims[1]);
      }
    }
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
        this.syncPageSizes(isOrig ? 'orig' : 'mod');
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
    if (this.destroyed || !tile.isConnected || tile.dataset.rendered === '1') return;
    const epoch = this.domEpoch;
    const key = `${side}:${pageNum}`;
    const pendingKey = `${epoch}:${side}:${pageNum}`;
    const existing = this.cache.get(key);
    if (existing && existing.holder === tile) return;

    const pending = this.pendingRenders.get(pendingKey);
    if (pending) return pending;

    const doc = side === 'orig' ? this.origDoc : this.modDoc;
    if (!doc || pageNum < 1 || pageNum > doc.numPages) return;

    let loader = tile.querySelector<HTMLElement>('.rl-pdf-tile-loading');
    if (!loader) {
      loader = document.createElement('div');
      loader.className = 'rl-pdf-tile-loading';
      loader.innerHTML = `<span class="rl-spin" aria-hidden="true"></span><span>Rendering page ${pageNum}…</span>`;
      tile.append(loader);
    }

    const task = (async () => {
      try {
        const page = await doc.getPage(pageNum);
        if (this.destroyed || epoch !== this.domEpoch || !tile.isConnected) {
          page.cleanup();
          return;
        }
        const unitVp = page.getViewport({ scale: 1 });
        const sizeMap = side === 'orig' ? this.pageSizesOrig : this.pageSizesMod;
        sizeMap.set(pageNum, [unitVp.width, unitVp.height]);
        this.applyTilePageSize(tile, unitVp.width, unitVp.height);

        const targetW = 680 * (this.zoom > 1.25 ? Math.min(2.0, this.zoom) : 1);
        const scale = Math.min(2.4, Math.max(1.2, targetW / Math.max(1, unitVp.width)));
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
        if (this.destroyed || epoch !== this.domEpoch || !tile.isConnected) {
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
        loader?.remove();
        this.pendingRenders.delete(pendingKey);
      }
    })();

    this.pendingRenders.set(pendingKey, task);
    return task;
  }

  private resolveDeletionAnchor(
    targetHunkIndex: number,
    modPageNum: number,
    fallbackHunk: { orig_boxes: PageBox[] },
  ): { x: number; y: number; w: number; h: number } {
    const blocks = [...this.cfg.diff.body_blocks, ...this.cfg.diff.footnote_blocks];
    if (blocks.length > 0) {
      const seq: { blockIdx: number; nonEqualIdx: number; modBoxes: PageBox[] }[] = [];
      let nonEq = 0;
      let matchPos = -1;
      blocks.forEach((b, bIdx) => {
        for (const h of b.hunks) {
          const curNonEq = h.op === 'equal' ? -1 : nonEq++;
          if (curNonEq === targetHunkIndex) matchPos = seq.length;
          seq.push({ blockIdx: bIdx, nonEqualIdx: curNonEq, modBoxes: h.mod_boxes });
        }
      });

      if (matchPos >= 0) {
        const myBlock = seq[matchPos]!.blockIdx;
        const pickOnPage = (boxes: PageBox[], fromEnd: boolean): PageBox | undefined => {
          const hits = boxes.filter((b) => b.page === modPageNum && (b.w > 0 || b.h > 0));
          return fromEnd ? hits[hits.length - 1] : hits[0];
        };

        for (let k = matchPos - 1; k >= 0; k--) {
          if (seq[k]!.blockIdx < myBlock - 4) break;
          const b = pickOnPage(seq[k]!.modBoxes, true);
          if (b) {
            return { x: b.x + b.w, y: b.y, w: 6, h: Math.max(10, b.h) };
          }
        }
        for (let k = matchPos + 1; k < seq.length; k++) {
          if (seq[k]!.blockIdx > myBlock + 4) break;
          const b = pickOnPage(seq[k]!.modBoxes, false);
          if (b) {
            return { x: Math.max(0, b.x - 4), y: b.y, w: 6, h: Math.max(10, b.h) };
          }
        }
      }
    }

    const fb =
      fallbackHunk.orig_boxes.find((b) => b.w > 0 || b.h > 0) ??
      fallbackHunk.orig_boxes[0] ?? { page: modPageNum, x: 40, y: 40, w: 6, h: 12 };
    return { x: fb.x, y: fb.y, w: 6, h: Math.max(10, fb.h) };
  }

  private collectOverlaysForSide(
    pairIdx: number,
    side: 'orig' | 'mod',
    pageNum: number,
    singlePageWithCarets = false,
  ): OverlaySpec[] {
    const overlays: OverlaySpec[] = [];
    const stopsForPair = this.plan.stops.filter((s) => s.pairIndex === pairIdx);

    for (const item of collectAnchoredHunks(this.cfg.diff, this.cfg.pairKind)) {
      const h = item.hunk;
      const matchedStop = stopsForPair.find((s) => s.hunkIndex === item.hunkIndex);

      if (singlePageWithCarets && side === 'mod') {
        if (h.op === 'insert' || h.op === 'move_to') {
          const cls: OverlaySpec['cls'] = h.op === 'move_to' ? 'rl-hl-mvt' : 'rl-hl-ins';
          for (const b of h.mod_boxes) {
            if (b.page !== pageNum) continue;
            overlays.push({ cls, rect: b, stopId: matchedStop?.id });
          }
        } else if ((h.op === 'delete' || h.op === 'move_from') && matchedStop) {
          const anchor = this.resolveDeletionAnchor(item.hunkIndex, pageNum, h);
          const snippet = h.text.trim().slice(0, 140);
          overlays.push({
            cls: h.op === 'move_from' ? 'rl-hl-mvf-caret' : 'rl-hl-del-caret',
            rect: anchor,
            stopId: matchedStop.id,
            title: snippet ? `${h.op === 'move_from' ? 'Moved' : 'Deleted'}: ${snippet}` : undefined,
          });
        }
        continue;
      }

      const boxes: PageBox[] = side === 'orig' ? h.orig_boxes : h.mod_boxes;
      const cls: OverlaySpec['cls'] =
        h.op === 'insert'
          ? 'rl-hl-ins'
          : h.op === 'move_to'
            ? 'rl-hl-mvt'
            : h.op === 'move_from'
              ? 'rl-hl-mvf'
              : 'rl-hl-del';
      for (const b of boxes) {
        if (b.page !== pageNum) continue;
        overlays.push({ cls, rect: b, stopId: matchedStop?.id });
      }
    }

    return overlays;
  }

  private createPageTile(
    pairIdx: number,
    side: 'orig' | 'mod',
    pageNum: number | null | undefined,
    missingCopy: string,
    singlePageWithCarets = false,
    captionSuffix = '',
  ): HTMLElement {
    const tile = document.createElement('div');
    tile.className = 'rl-pdf-tile';

    const cap = document.createElement('div');
    cap.className = 'rl-pdf-caption';
    cap.textContent = pageNum
      ? `${side === 'orig' ? 'Original' : 'Modified'} · page ${pageNum}${captionSuffix}`
      : side === 'orig'
        ? 'Original'
        : 'Modified';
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

    const canvasSlot = document.createElement('div');
    canvasSlot.className = 'rl-pdf-canvasslot';
    pageBox.append(canvasSlot);

    const overlayLayer = document.createElement('div');
    overlayLayer.className = 'rl-pdf-overlays';
    const overlays = this.collectOverlaysForSide(
      pairIdx,
      side,
      pageNum,
      singlePageWithCarets,
    );
    for (const ov of overlays) {
      const box = document.createElement('div');
      box.className = `rl-hl ${ov.cls}`;
      if (ov.stopId) box.dataset.origStop = String(ov.stopId);
      if (ov.title) box.title = ov.title;
      box.dataset.xPt = String(ov.rect.x);
      box.dataset.yPt = String(ov.rect.y);
      box.dataset.wPt = String(ov.rect.w);
      box.dataset.hPt = String(ov.rect.h);
      if (ov.stopId) {
        box.addEventListener('click', () => {
          this.focusStop(ov.stopId!, false);
          this.cfg.onActiveStopChange?.(ov.stopId!);
        });
      }
      overlayLayer.append(box);
    }
    pageBox.append(overlayLayer);
    this.applyTilePageSize(pageBox, wPt, hPt);
    tile.append(pageBox);
    this.observer?.observe(pageBox);
    return tile;
  }

  private buildDom(): void {
    this.domEpoch += 1;
    this.pendingRenders.clear();
    this.cache.clear();
    this.observer?.disconnect();
    this.rowElements.length = 0;
    this.cfg.host.style.setProperty('--rl-orig-zoom', this.zoom.toFixed(3));
    this.cfg.host.replaceChildren();

    const frag = document.createDocumentFragment();
    this.plan.pairs.forEach((pm, pairIdx) => {
      const row = document.createElement('div');
      row.className = 'rl-pdf-spread';
      row.dataset.pairIndex = String(pairIdx);

      if (this.cfg.pairKind === 'pdf-pdf') {
        if (this.layout === 'dual') {
          row.classList.add('rl-pdf-spread-dual');
          row.append(
            this.createPageTile(pairIdx, 'orig', pm.orig_page, 'Page inserted here — not in original'),
          );
          row.append(
            this.createPageTile(pairIdx, 'mod', pm.mod_page, 'Page removed from modified'),
          );
        } else {
          row.classList.add('rl-pdf-spread-single');
          if (pm.mod_page) {
            row.append(this.createPageTile(pairIdx, 'mod', pm.mod_page, '', true));
          } else {
            row.append(
              this.createPageTile(pairIdx, 'orig', pm.orig_page, 'No page preview available', false, ' (removed)'),
            );
          }
        }
      } else {
        row.classList.add('rl-pdf-spread-single');
        const pdfSide: 'orig' | 'mod' = this.cfg.targetSide === 'modified' ? 'mod' : 'orig';
        const pdfPage = pdfSide === 'mod' ? pm.mod_page : pm.orig_page;
        row.append(
          this.createPageTile(pairIdx, pdfSide, pdfPage, 'No corresponding PDF page', pdfSide === 'mod'),
        );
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

  setLayout(layout: OriginalLayout): void {
    if (this.layout === layout) return;
    this.layout = layout;
    this.buildDom();
    this.applyPagesFilter();
    this.activeStop = Math.min(this.activeStop, this.plan.stops.length);
    if (this.activeStop > 0) {
      this.focusStop(this.activeStop, false);
    }
  }

  setZoom(zoom: number): void {
    const clamped = Math.max(0.5, Math.min(2.0, zoom));
    this.zoom = clamped;
    this.cfg.host.style.setProperty('--rl-orig-zoom', clamped.toFixed(3));
    const effectiveScaleZoom = clamped > 1.25 ? Math.round(clamped * 4) / 4 : 1;
    if (effectiveScaleZoom !== this.lastRenderZoomTier) {
      this.lastRenderZoomTier = effectiveScaleZoom;
      this.domEpoch += 1;
      this.pendingRenders.clear();
      this.cache.clear();
      this.triggerVisibleRenders();
    }
  }

  async waitForVisibleRenders(): Promise<void> {
    this.triggerVisibleRenders();
    if (this.pendingRenders.size === 0) return;
    const safetyTimeout = new Promise<void>((resolve) => setTimeout(resolve, 4000));
    await Promise.race([
      Promise.allSettled(this.pendingRenders.values()).then(() => undefined),
      safetyTimeout,
    ]);
  }

  setPagesShown(which: 'all' | 'changed'): void {
    if (this.pagesShown === which) return;
    this.pagesShown = which;
    this.applyPagesFilter();
  }

  getStopsCount(): number {
    return this.plan.stops.length;
  }

  getStops(): readonly OriginalStop[] {
    return this.plan.stops;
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
    this.domEpoch += 1;
    this.pendingRenders.clear();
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
