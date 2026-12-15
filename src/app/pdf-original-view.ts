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
  PageBox,
  PageMatch,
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
  private domEpoch = 0;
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

  private applyTilePageSize(pageBox: HTMLElement, wPt: number, hPt: number): void {
    const safeW = Math.max(1, wPt);
    const safeH = Math.max(1, hPt);
    pageBox.style.aspectRatio = `${safeW} / ${safeH}`;
    for (const hl of Array.from(pageBox.querySelectorAll<HTMLElement>('.rl-hl[data-x-pt]'))) {
      const xPt = Number(hl.dataset.xPt);
      const yPt = Number(hl.dataset.yPt);
      const wBoxPt = Number(hl.dataset.wPt);
      const hBoxPt = Number(hl.dataset.hPt);
      hl.style.left = `${Math.max(0, Math.min(99, (xPt / safeW) * 100)).toFixed(3)}%`;
      hl.style.top = `${Math.max(0, Math.min(99, (yPt / safeH) * 100)).toFixed(3)}%`;
      hl.style.width = `${Math.max(0.4, Math.min(100, (wBoxPt / safeW) * 100)).toFixed(3)}%`;
      hl.style.height = `${Math.max(0.4, Math.min(100, (hBoxPt / safeH) * 100)).toFixed(3)}%`;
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
        this.pendingRenders.delete(pendingKey);
      }
    })();

    this.pendingRenders.set(pendingKey, task);
    return task;
  }

  private collectOverlaysForSide(
    pairIdx: number,
    side: 'orig' | 'mod',
    pageNum: number,
  ): OverlaySpec[] {
    const out: OverlaySpec[] = [];
    const stopsForPair = this.plan.stops.filter((s) => s.pairIndex === pairIdx);

    for (const item of collectAnchoredHunks(this.cfg.diff, this.cfg.pairKind)) {
      const h = item.hunk;
      const boxes: PageBox[] = side === 'orig' ? h.orig_boxes : h.mod_boxes;
      const cls: 'rl-hl-ins' | 'rl-hl-del' =
        h.op === 'insert' || h.op === 'move_to' ? 'rl-hl-ins' : 'rl-hl-del';
      const matchedStop = stopsForPair.find((s) => s.hunkIndex === item.hunkIndex);
      for (const b of boxes) {
        if (b.page !== pageNum) continue;
        out.push({ cls, rect: b, stopId: matchedStop?.id });
      }
    }

    if (this.cfg.pairKind === 'pdf-pdf' && this.visualDiffOn) {
      for (let visualIndex = 0; visualIndex < this.cfg.visualBoxes.length; visualIndex++) {
        const vb = this.cfg.visualBoxes[visualIndex]!;
        const vbPage = side === 'orig' ? vb.orig_page : vb.mod_page;
        if (vbPage !== pageNum) continue;
        const matchedStop = stopsForPair.find((s) => s.visualIndex === visualIndex);
        out.push({ cls: 'rl-hl-vis', rect: vb.bbox, stopId: matchedStop?.id });
      }
    }

    return out;
  }

  private collectWordStripEntries(pm: PageMatch, pairIdx: number): WordStripEntry[] {
    if (this.cfg.pairKind !== 'word-pdf') return [];
    const stopsForPair = this.plan.stops.filter((s) => s.pairIndex === pairIdx);
    const entries: WordStripEntry[] = [];
    for (const item of collectAnchoredHunks(this.cfg.diff, 'word-pdf')) {
      const origMatch = pm.orig_page && item.origPage === pm.orig_page;
      const modMatch = pm.mod_page && item.modPage === pm.mod_page;
      if (!origMatch && !modMatch) continue;
      const h = item.hunk;
      const kind =
        h.op === 'insert'
          ? 'ins'
          : h.op === 'delete'
            ? 'del'
            : h.op === 'move_from'
              ? 'mvf'
              : 'mvt';
      const st = stopsForPair.find((s) => s.hunkIndex === item.hunkIndex);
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
    cap.textContent = pageNum
      ? `${side === 'orig' ? 'Original' : 'Modified'} · page ${pageNum}`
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
    for (const ov of this.collectOverlaysForSide(pairIdx, side, pageNum)) {
      const box = document.createElement('div');
      box.className = `rl-hl ${ov.cls}`;
      if (ov.stopId) box.dataset.origStop = String(ov.stopId);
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
          none.textContent = 'No edits anchored on this page.';
          strip.append(none);
        } else {
          for (const it of items) {
            const card = document.createElement('div');
            card.className = `rl-word-card rl-word-card-${it.kind}`;
            if (it.stopId) {
              card.dataset.origStop = String(it.stopId);
              card.addEventListener('click', () => {
                this.focusStop(it.stopId!, false);
                this.cfg.onActiveStopChange?.(it.stopId!);
              });
            }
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
    this.activeStop = Math.min(this.activeStop, this.plan.stops.length);
    if (this.activeStop > 0) {
      this.focusStop(this.activeStop, false);
    }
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
