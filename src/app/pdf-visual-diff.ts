/**
 * Fingerprint-gated streaming visual pixel diff engine for Phase 1 (PDF-to-PDF).
 *
 * Lives strictly under `src/app/` (reusing `./pdf-raster`), keeping both `src/producer/`
 * and `src/checker/` clean. Pairs whose per-page non-text graphics fingerprint matches and
 * neither side required OCR are skipped in ~0 ms; remaining matched pairs stream sequentially
 * at 150 DPI, undergo integer translation alignment, mask dilated text boxes on both sides so
 * text reflow produces zero visual noise, and cluster non-text ink differences into `VisualDiffBox[]`.
 */
import type { VisualPairAudit } from '../checker/pdf-compare-check';
import type {
  CanonicalDoc,
  IrBlock,
  OcrPageInput,
  PageFingerprint,
  PdfAnalysis,
  PdfCompareOutput,
  VisualDiffBox,
} from '../producer/pdf-protocol';
import { renderPdfPagesToRgba, type RenderedPdfPage } from './pdf-raster';

export interface VisualDiffProgress {
  completed: number;
  total: number;
  origPage: number;
  modPage: number;
}

export interface VisualDiffOptions {
  origOcrPages?: OcrPageInput[];
  modOcrPages?: OcrPageInput[];
  onProgress?: (progress: VisualDiffProgress) => void;
  rasterize?: (
    pdfBytes: Uint8Array,
    pageNumbers: number[],
    opts?: { targetDpi?: number; maxDim?: number; signal?: AbortSignal },
  ) => AsyncIterable<RenderedPdfPage>;
}

export interface VisualDiffResult {
  boxes: VisualDiffBox[];
  auditedPairs: VisualPairAudit[];
}

interface PtRect {
  x: number;
  y: number;
  w: number;
  h: number;
}

const DIFF_DPI = 150;
const DIFF_MAX_DIM = 2400;
const MAX_SHIFT_PX = 8;
const DIFF_THRESHOLD = 45;
const NEIGHBOR_THRESHOLD = 38;
const CELL_SIZE = 8;
const MIN_CELL_PIXELS = 3;
const MIN_CLUSTER_PIXELS = 45;
const EDGE_MASK_PX = 4;

function throwIfCancelled(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw new DOMException('Visual diff cancelled', 'AbortError');
  }
}

function collectTextRectsForPages(doc: CanonicalDoc, ocrPages?: OcrPageInput[]): Map<number, PtRect[]> {
  const byPage = new Map<number, PtRect[]>();
  const pushRect = (page: number, rect: PtRect): void => {
    if (!Number.isFinite(page) || page < 1) return;
    if (rect.w <= 0 || rect.h <= 0) return;
    let list = byPage.get(page);
    if (!list) {
      list = [];
      byPage.set(page, list);
    }
    list.push(rect);
  };

  const visitBlocks = (blocks: IrBlock[]): void => {
    for (const block of blocks) {
      for (const tok of block.tokens) {
        pushRect(tok.page, { x: tok.x, y: tok.y, w: tok.w, h: tok.h });
      }
      if (block.cells) {
        for (const cell of block.cells) {
          for (const tok of cell) {
            pushRect(tok.page, { x: tok.x, y: tok.y, w: tok.w, h: tok.h });
          }
        }
      }
    }
  };

  visitBlocks(doc.body_blocks);
  visitBlocks(doc.footnote_blocks);

  if (ocrPages) {
    for (const p of ocrPages) {
      for (const line of p.lines) {
        pushRect(p.page, { x: line.x, y: line.y, w: line.w, h: line.h });
      }
    }
  }

  return byPage;
}

function toGrayscale(rgba: Uint8ClampedArray, width: number, height: number): Uint8Array {
  const len = width * height;
  const gray = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    const o = i * 4;
    const a = rgba[o + 3] ?? 255;
    if (a < 16) {
      gray[i] = 255;
    } else {
      // ITU-R BT.601 luma blended onto white page ground
      const luma = (rgba[o]! * 77 + rgba[o + 1]! * 150 + rgba[o + 2]! * 29) >> 8;
      gray[i] = a === 255 ? luma : Math.round((luma * a + 255 * (255 - a)) / 255);
    }
  }
  return gray;
}

/**
 * Estimates `(dx, dy)` in `[-8..8]` px such that `mod[x + dx, y + dy]` aligns best
 * with `orig[x, y]`. Uses truncated L1 loss (`cap = 40`) so small newly added
 * signatures or stamps cannot drag the global alignment away from matching page anchors.
 */
function estimateTranslation(
  origGray: Uint8Array,
  origW: number,
  origH: number,
  modGray: Uint8Array,
  modW: number,
  modH: number,
): { dx: number; dy: number } {
  const minW = Math.min(origW, modW);
  const minH = Math.min(origH, modH);
  if (minW <= MAX_SHIFT_PX * 4 || minH <= MAX_SHIFT_PX * 4) {
    return { dx: 0, dy: 0 };
  }

  const xStart = Math.max(MAX_SHIFT_PX, Math.round(minW * 0.06));
  const xEnd = Math.min(minW - MAX_SHIFT_PX, Math.round(minW * 0.94));
  const yStart = Math.max(MAX_SHIFT_PX, Math.round(minH * 0.06));
  const yEnd = Math.min(minH - MAX_SHIFT_PX, Math.round(minH * 0.94));
  const sampleStep = 8;

  const evalShift = (dx: number, dy: number): number => {
    let sum = 0;
    let count = 0;
    for (let y = yStart; y < yEnd; y += sampleStep) {
      const rowA = y * origW;
      const rowB = (y + dy) * modW;
      for (let x = xStart; x < xEnd; x += sampleStep) {
        const d = Math.abs(origGray[rowA + x]! - modGray[rowB + x + dx]!);
        sum += d > 40 ? 40 : d;
        count += 1;
      }
    }
    return count > 0 ? sum / count : 0;
  };

  let bestDx = 0;
  let bestDy = 0;
  let bestScore = evalShift(0, 0);

  for (let dy = -MAX_SHIFT_PX; dy <= MAX_SHIFT_PX; dy += 2) {
    for (let dx = -MAX_SHIFT_PX; dx <= MAX_SHIFT_PX; dx += 2) {
      if (dx === 0 && dy === 0) continue;
      const score = evalShift(dx, dy);
      const dist = dx * dx + dy * dy;
      const bestDist = bestDx * bestDx + bestDy * bestDy;
      if (score < bestScore - 1e-6 || (Math.abs(score - bestScore) <= 1e-6 && dist < bestDist)) {
        bestScore = score;
        bestDx = dx;
        bestDy = dy;
      }
    }
  }

  const baseDx = bestDx;
  const baseDy = bestDy;
  for (let dy = baseDy - 1; dy <= baseDy + 1; dy++) {
    for (let dx = baseDx - 1; dx <= baseDx + 1; dx++) {
      if (Math.abs(dx) > MAX_SHIFT_PX || Math.abs(dy) > MAX_SHIFT_PX) continue;
      const score = evalShift(dx, dy);
      const dist = dx * dx + dy * dy;
      const bestDist = bestDx * bestDx + bestDy * bestDy;
      if (score < bestScore - 1e-6 || (Math.abs(score - bestScore) <= 1e-6 && dist < bestDist)) {
        bestScore = score;
        bestDx = dx;
        bestDy = dy;
      }
    }
  }

  return { dx: bestDx, dy: bestDy };
}

function buildTextMask(
  width: number,
  height: number,
  origRects: PtRect[],
  origScaleX: number,
  origScaleY: number,
  modRects: PtRect[],
  modScaleX: number,
  modScaleY: number,
  dx: number,
  dy: number,
): Uint8Array {
  const mask = new Uint8Array(width * height);
  const padX = Math.max(6, Math.round(origScaleX * 4));
  const padY = Math.max(6, Math.round(origScaleY * 4));

  const fillRect = (x0Raw: number, y0Raw: number, x1Raw: number, y1Raw: number): void => {
    const x0 = Math.max(0, Math.floor(x0Raw));
    const y0 = Math.max(0, Math.floor(y0Raw));
    const x1 = Math.min(width, Math.ceil(x1Raw));
    const y1 = Math.min(height, Math.ceil(y1Raw));
    for (let y = y0; y < y1; y++) {
      mask.fill(1, y * width + x0, y * width + x1);
    }
  };

  for (const r of origRects) {
    fillRect(
      r.x * origScaleX - padX,
      r.y * origScaleY - padY,
      (r.x + r.w) * origScaleX + padX,
      (r.y + r.h) * origScaleY + padY,
    );
  }
  for (const r of modRects) {
    fillRect(
      r.x * modScaleX - dx - padX,
      r.y * modScaleY - dy - padY,
      (r.x + r.w) * modScaleX - dx + padX,
      (r.y + r.h) * modScaleY - dy + padY,
    );
  }

  return mask;
}

function minNeighborDiff(
  val: number,
  other: Uint8Array,
  otherW: number,
  otherH: number,
  cx: number,
  cy: number,
): number {
  let best = 255;
  const y0 = Math.max(0, cy - 1);
  const y1 = Math.min(otherH - 1, cy + 1);
  const x0 = Math.max(0, cx - 1);
  const x1 = Math.min(otherW - 1, cx + 1);
  for (let ny = y0; ny <= y1; ny++) {
    const row = ny * otherW;
    for (let nx = x0; nx <= x1; nx++) {
      const d = Math.abs(val - other[row + nx]!);
      if (d < best) best = d;
    }
  }
  return best;
}

function diffFramesToBoxes(
  origFrame: RenderedPdfPage,
  modFrame: RenderedPdfPage,
  origRects: PtRect[],
  modRects: PtRect[],
): VisualDiffBox[] {
  const origGray = toGrayscale(origFrame.rgba, origFrame.width, origFrame.height);
  const modGray = toGrayscale(modFrame.rgba, modFrame.width, modFrame.height);
  const { dx, dy } = estimateTranslation(
    origGray,
    origFrame.width,
    origFrame.height,
    modGray,
    modFrame.width,
    modFrame.height,
  );

  const w = Math.min(origFrame.width, modFrame.width);
  const h = Math.min(origFrame.height, modFrame.height);
  const origScaleX = origFrame.width / Math.max(1, origFrame.pdfWidthPt);
  const origScaleY = origFrame.height / Math.max(1, origFrame.pdfHeightPt);
  const modScaleX = modFrame.width / Math.max(1, modFrame.pdfWidthPt);
  const modScaleY = modFrame.height / Math.max(1, modFrame.pdfHeightPt);

  const mask = buildTextMask(
    w,
    h,
    origRects,
    origScaleX,
    origScaleY,
    modRects,
    modScaleX,
    modScaleY,
    dx,
    dy,
  );

  const cols = Math.ceil(w / CELL_SIZE);
  const rows = Math.ceil(h / CELL_SIZE);
  const cellCounts = new Uint16Array(cols * rows);
  const cellMinX = new Uint16Array(cols * rows).fill(0xffff);
  const cellMaxX = new Uint16Array(cols * rows);
  const cellMinY = new Uint16Array(cols * rows).fill(0xffff);
  const cellMaxY = new Uint16Array(cols * rows);

  const xMin = EDGE_MASK_PX + Math.max(0, -dx);
  const xMax = w - EDGE_MASK_PX - Math.max(0, dx);
  const yMin = EDGE_MASK_PX + Math.max(0, -dy);
  const yMax = h - EDGE_MASK_PX - Math.max(0, dy);

  for (let y = yMin; y < yMax; y++) {
    const rowMask = y * w;
    const rowOrig = y * origFrame.width;
    const rowMod = (y + dy) * modFrame.width;
    const cy = Math.floor(y / CELL_SIZE);
    for (let x = xMin; x < xMax; x++) {
      if (mask[rowMask + x]) continue;
      const gA = origGray[rowOrig + x]!;
      const gB = modGray[rowMod + x + dx]!;
      if (Math.abs(gA - gB) <= DIFF_THRESHOLD) continue;
      const distA = minNeighborDiff(gA, modGray, modFrame.width, modFrame.height, x + dx, y + dy);
      const distB = minNeighborDiff(gB, origGray, origFrame.width, origFrame.height, x, y);
      if (distA <= NEIGHBOR_THRESHOLD && distB <= NEIGHBOR_THRESHOLD) {
        continue;
      }

      const cx = Math.floor(x / CELL_SIZE);
      const cIdx = cy * cols + cx;
      cellCounts[cIdx]! += 1;
      if (x < cellMinX[cIdx]!) cellMinX[cIdx] = x;
      if (x > cellMaxX[cIdx]!) cellMaxX[cIdx] = x;
      if (y < cellMinY[cIdx]!) cellMinY[cIdx] = y;
      if (y > cellMaxY[cIdx]!) cellMaxY[cIdx] = y;
    }
  }

  const activeCells = new Uint8Array(cols * rows);
  for (let i = 0; i < cellCounts.length; i++) {
    if (cellCounts[i]! >= MIN_CELL_PIXELS) activeCells[i] = 1;
  }

  // Dilate active grid cells by 1 step so nearby pen strokes of a single signature merge
  const visited = new Uint8Array(cols * rows);
  const boxes: VisualDiffBox[] = [];

  for (let sy = 0; sy < rows; sy++) {
    for (let sx = 0; sx < cols; sx++) {
      const startIdx = sy * cols + sx;
      if (!activeCells[startIdx] || visited[startIdx]) continue;
      visited[startIdx] = 1;

      const queue: number[] = [startIdx];
      let head = 0;
      let pxCount = 0;
      let bx0 = w;
      let by0 = h;
      let bx1 = 0;
      let by1 = 0;

      while (head < queue.length) {
        const idx = queue[head++]!;
        const cx = idx % cols;
        const cy = (idx - cx) / cols;

        if (activeCells[idx]) {
          pxCount += cellCounts[idx]!;
          if (cellMinX[idx]! < bx0) bx0 = cellMinX[idx]!;
          if (cellMaxX[idx]! > bx1) bx1 = cellMaxX[idx]!;
          if (cellMinY[idx]! < by0) by0 = cellMinY[idx]!;
          if (cellMaxY[idx]! > by1) by1 = cellMaxY[idx]!;
        }

        const r0 = Math.max(0, cy - 2);
        const r1 = Math.min(rows - 1, cy + 2);
        const c0 = Math.max(0, cx - 2);
        const c1 = Math.min(cols - 1, cx + 2);
        for (let ny = r0; ny <= r1; ny++) {
          for (let nx = c0; nx <= c1; nx++) {
            const nIdx = ny * cols + nx;
            if (!visited[nIdx] && activeCells[nIdx]) {
              visited[nIdx] = 1;
              queue.push(nIdx);
            }
          }
        }
      }

      if (pxCount < MIN_CLUSTER_PIXELS) continue;

      const xPtRaw = (bx0 + dx) / modScaleX;
      const yPtRaw = (by0 + dy) / modScaleY;
      const x2PtRaw = (bx1 + 1 + dx) / modScaleX;
      const y2PtRaw = (by1 + 1 + dy) / modScaleY;

      const xPt = Math.max(0, Math.min(modFrame.pdfWidthPt - 1, xPtRaw));
      const yPt = Math.max(0, Math.min(modFrame.pdfHeightPt - 1, yPtRaw));
      const wPt = Math.max(0, Math.min(modFrame.pdfWidthPt - xPt, x2PtRaw - xPt));
      const hPt = Math.max(0, Math.min(modFrame.pdfHeightPt - yPt, y2PtRaw - yPt));

      const bigEnough = (wPt >= 6 && hPt >= 6) || (wPt >= 8 && hPt >= 4);
      if (!bigEnough) continue;

      boxes.push({
        orig_page: origFrame.page,
        mod_page: modFrame.page,
        bbox: {
          x: Number(xPt.toFixed(2)),
          y: Number(yPt.toFixed(2)),
          w: Number(wPt.toFixed(2)),
          h: Number(hPt.toFixed(2)),
        },
        changed_pixel_count: pxCount,
      });
    }
  }

  return boxes;
}

/**
 * Computes streaming fingerprint-gated visual pixel diffs across candidate matched PDF pairs.
 */
export async function computeStreamingVisualDiff(
  origBytes: Uint8Array,
  modBytes: Uint8Array,
  analysisOrig: PdfAnalysis,
  analysisMod: PdfAnalysis,
  diff: PdfCompareOutput,
  options: VisualDiffOptions = {},
  signal?: AbortSignal,
): Promise<VisualDiffResult> {
  throwIfCancelled(signal);

  const origOcrSet = new Set(analysisOrig.pages_needing_ocr.map((p) => p.page));
  const modOcrSet = new Set(analysisMod.pages_needing_ocr.map((p) => p.page));
  const origFpMap = new Map<number, PageFingerprint>(
    analysisOrig.visual_fingerprints.map((f) => [f.page, f]),
  );
  const modFpMap = new Map<number, PageFingerprint>(
    analysisMod.visual_fingerprints.map((f) => [f.page, f]),
  );

  const rawPageMap =
    diff.page_map.length > 0 || analysisOrig.doc.page_count !== 1 || analysisMod.doc.page_count !== 1
      ? diff.page_map
      : [{ orig_page: 1, mod_page: 1, kind: 'matched' as const }];

  const candidates: { origPage: number; modPage: number }[] = [];
  for (const pm of rawPageMap) {
    if (pm.kind !== 'matched' || !pm.orig_page || !pm.mod_page) continue;
    const fpA = origFpMap.get(pm.orig_page);
    const fpB = modFpMap.get(pm.mod_page);
    const ocrInvolved = origOcrSet.has(pm.orig_page) || modOcrSet.has(pm.mod_page);
    const fpDiffers = !fpA || !fpB || fpA.digest !== fpB.digest;
    if (ocrInvolved || fpDiffers) {
      candidates.push({ origPage: pm.orig_page, modPage: pm.mod_page });
    }
  }

  if (candidates.length === 0) {
    return { boxes: [], auditedPairs: [] };
  }

  const origRectsByPage = collectTextRectsForPages(analysisOrig.doc, options.origOcrPages);
  const modRectsByPage = collectTextRectsForPages(analysisMod.doc, options.modOcrPages);
  const rasterize =
    options.rasterize ??
    ((pdfBytes, pages, opts) => renderPdfPagesToRgba(pdfBytes, pages, opts));

  const boxes: VisualDiffBox[] = [];
  const auditedPairs: VisualPairAudit[] = [];

  const origIter = rasterize(
    origBytes,
    candidates.map((c) => c.origPage),
    { targetDpi: DIFF_DPI, maxDim: DIFF_MAX_DIM, signal },
  )[Symbol.asyncIterator]();
  const modIter = rasterize(
    modBytes,
    candidates.map((c) => c.modPage),
    { targetDpi: DIFF_DPI, maxDim: DIFF_MAX_DIM, signal },
  )[Symbol.asyncIterator]();

  try {
    for (let i = 0; i < candidates.length; i++) {
      throwIfCancelled(signal);
      const { origPage, modPage } = candidates[i]!;
      const nextA = await origIter.next();
      throwIfCancelled(signal);
      const nextB = await modIter.next();
      throwIfCancelled(signal);

      const frameA = nextA.done ? undefined : nextA.value;
      const frameB = nextB.done ? undefined : nextB.value;

      if (frameA && frameB) {
        const pairBoxes = diffFramesToBoxes(
          frameA,
          frameB,
          origRectsByPage.get(origPage) ?? [],
          modRectsByPage.get(modPage) ?? [],
        );
        boxes.push(...pairBoxes);
      }

      auditedPairs.push({ origPage, modPage, kind: 'matched' });
      options.onProgress?.({
        completed: i + 1,
        total: candidates.length,
        origPage,
        modPage,
      });
    }
  } finally {
    await origIter.return?.().catch(() => undefined);
    await modIter.return?.().catch(() => undefined);
  }

  return {
    boxes,
    auditedPairs,
  };
}
