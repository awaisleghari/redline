/**
 * Pure TypeScript preprocessing & postprocessing helpers for client-side PP-OCRv6 Small.
 * Zero DOM or third-party dependencies so unit tests and Worker execute cleanly in isolation.
 */

export const OCR_CACHE_NAME = 'redline-ocr-models-v1';
export const DET_MAX_SIDE = 960;
export const MAX_REC_WIDTH = 4096;
export const SKEW_MIN_DEG = 0.75;

export interface PinnedOcrModelSpec {
  key: 'det' | 'rec' | 'dict';
  name: string;
  url: string;
  size: number;
  sha256: string;
  contentType: string;
}

export const OCR_MODELS: readonly PinnedOcrModelSpec[] = [
  {
    key: 'det',
    name: 'pp-ocrv6_small_det.onnx',
    url: '/ocr-models/v1/pp-ocrv6_small_det.onnx',
    size: 9_880_512,
    sha256: 'd73e0058b7a8086bbd57f3d10b8bcd4ff95363f67e06e2762b5e814fe9c9410e',
    contentType: 'application/octet-stream',
  },
  {
    key: 'rec',
    name: 'pp-ocrv6_small_rec.onnx',
    url: '/ocr-models/v1/pp-ocrv6_small_rec.onnx',
    size: 21_159_378,
    sha256: '5435fd747c9e0efe15a96d0b378d5bd157e9492ed8fd80edf08f30d02fa24634',
    contentType: 'application/octet-stream',
  },
  {
    key: 'dict',
    name: 'ppocrv6_dict.txt',
    url: '/ocr-models/v1/ppocrv6_dict.txt',
    size: 74_947,
    sha256: 'b5f2bfe2bdd9448429e3e82b51c789775d9b42f2403d082b00662eb77e401c5d',
    contentType: 'text/plain; charset=utf-8',
  },
] as const;

export interface PixelBox {
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface DbBox extends PixelBox {
  detScore: number;
}

export function rgbaToLuma(rgba: Uint8ClampedArray, width: number, height: number): Uint8Array {
  const len = width * height;
  const luma = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    const p = i * 4;
    const r = rgba[p] ?? 255;
    const g = rgba[p + 1] ?? 255;
    const b = rgba[p + 2] ?? 255;
    luma[i] = Math.round(0.299 * r + 0.587 * g + 0.114 * b);
  }
  return luma;
}

/**
 * Estimates clockwise page skew angle in [-5°, +5°] using projection-profile energy.
 * Positive angles represent clockwise tilt (text baseline slopes downward from left to right).
 */
export function estimateSkewAngleDeg(luma: Uint8Array, width: number, height: number): number {
  if (width < 32 || height < 32) return 0;

  const longest = Math.max(width, height);
  const step = Math.max(1, Math.ceil(longest / 600));
  const scaledW = Math.floor(width / step);
  const scaledH = Math.floor(height / step);
  if (scaledW < 16 || scaledH < 16) return 0;

  const cx = scaledW * 0.5;
  const cy = scaledH * 0.5;
  const minX = Math.floor(scaledW * 0.08);
  const maxX = Math.ceil(scaledW * 0.92);
  const minY = Math.floor(scaledH * 0.08);
  const maxY = Math.ceil(scaledH * 0.92);

  const ptsX: number[] = [];
  const ptsY: number[] = [];
  for (let sy = minY; sy < maxY; sy++) {
    const oy = sy * step;
    for (let sx = minX; sx < maxX; sx++) {
      const ox = sx * step;
      if ((luma[oy * width + ox] ?? 255) < 200) {
        ptsX.push(sx - cx);
        ptsY.push(sy - cy);
      }
    }
  }
  if (ptsX.length < 40) return 0;

  // Subsample evenly if page is ultra-dense to bound sweep latency cleanly.
  let sampleX = ptsX;
  let sampleY = ptsY;
  const maxPts = 16_000;
  if (ptsX.length > maxPts) {
    const stride = Math.ceil(ptsX.length / maxPts);
    sampleX = [];
    sampleY = [];
    for (let i = 0; i < ptsX.length; i += stride) {
      sampleX.push(ptsX[i]!);
      sampleY.push(ptsY[i]!);
    }
  }

  const halfBins = Math.ceil(Math.hypot(scaledW, scaledH) * 0.6) + 4;
  const hist = new Int32Array(halfBins * 2 + 1);

  const scoreAngle = (deg: number): number => {
    const theta = (deg * Math.PI) / 180;
    const cos = Math.cos(theta);
    const sin = Math.sin(theta);
    hist.fill(0);
    for (let i = 0; i < sampleX.length; i++) {
      const yProj = -sampleX[i]! * sin + sampleY[i]! * cos;
      const bin = Math.round(yProj) + halfBins;
      if (bin >= 0 && bin < hist.length) hist[bin] = (hist[bin] ?? 0) + 1;
    }
    let energy = 0;
    for (let k = 1; k < hist.length; k++) {
      const diff = (hist[k] ?? 0) - (hist[k - 1] ?? 0);
      energy += diff * diff;
    }
    return energy;
  };

  let bestCoarse = 0;
  let bestCoarseScore = -1;
  for (let deg = -5.0; deg <= 5.0001; deg += 0.5) {
    const rounded = Math.round(deg * 2) / 2;
    const s = scoreAngle(rounded);
    if (s > bestCoarseScore || (s === bestCoarseScore && Math.abs(rounded) < Math.abs(bestCoarse))) {
      bestCoarseScore = s;
      bestCoarse = rounded;
    }
  }

  let bestFine = bestCoarse;
  let bestFineScore = -1;
  const lo = Math.max(-5.0, bestCoarse - 0.5);
  const hi = Math.min(5.0, bestCoarse + 0.5);
  for (let deg = lo; deg <= hi + 1e-6; deg += 0.125) {
    const rounded = Math.round(deg * 8) / 8;
    const s = scoreAngle(rounded);
    if (s > bestFineScore || (s === bestFineScore && Math.abs(rounded) < Math.abs(bestFine))) {
      bestFineScore = s;
      bestFine = rounded;
    }
  }

  return bestFine;
}

/**
 * Counter-rotates RGBA page image by -angleDeg when |angleDeg| >= SKEW_MIN_DEG (0.75°).
 * Out-of-bounds pixels default to crisp white (#ffffff).
 */
export function deskewRgba(
  rgba: Uint8ClampedArray,
  width: number,
  height: number,
  angleDeg: number,
): { rgba: Uint8ClampedArray; appliedAngleDeg: number } {
  if (Math.abs(angleDeg) < SKEW_MIN_DEG) {
    return { rgba, appliedAngleDeg: 0 };
  }

  const out = new Uint8ClampedArray(width * height * 4);
  const cx = width * 0.5;
  const cy = height * 0.5;
  const theta = (angleDeg * Math.PI) / 180;
  const cos = Math.cos(theta);
  const sin = Math.sin(theta);

  for (let dy = 0; dy < height; dy++) {
    const ry = dy - cy;
    for (let dx = 0; dx < width; dx++) {
      const rx = dx - cx;
      const sx = cx + rx * cos - ry * sin;
      const sy = cy + rx * sin + ry * cos;
      const outIdx = (dy * width + dx) * 4;

      if (sx < 0 || sx > width - 1 || sy < 0 || sy > height - 1) {
        out[outIdx] = 255;
        out[outIdx + 1] = 255;
        out[outIdx + 2] = 255;
        out[outIdx + 3] = 255;
        continue;
      }

      const x0 = Math.floor(sx);
      const y0 = Math.floor(sy);
      const x1 = Math.min(width - 1, x0 + 1);
      const y1 = Math.min(height - 1, y0 + 1);
      const fx = sx - x0;
      const fy = sy - y0;

      const i00 = (y0 * width + x0) * 4;
      const i10 = (y0 * width + x1) * 4;
      const i01 = (y1 * width + x0) * 4;
      const i11 = (y1 * width + x1) * 4;

      const w00 = (1 - fx) * (1 - fy);
      const w10 = fx * (1 - fy);
      const w01 = (1 - fx) * fy;
      const w11 = fx * fy;

      out[outIdx] = Math.round((rgba[i00] ?? 255) * w00 + (rgba[i10] ?? 255) * w10 + (rgba[i01] ?? 255) * w01 + (rgba[i11] ?? 255) * w11);
      out[outIdx + 1] = Math.round((rgba[i00 + 1] ?? 255) * w00 + (rgba[i10 + 1] ?? 255) * w10 + (rgba[i01 + 1] ?? 255) * w01 + (rgba[i11 + 1] ?? 255) * w11);
      out[outIdx + 2] = Math.round((rgba[i00 + 2] ?? 255) * w00 + (rgba[i10 + 2] ?? 255) * w10 + (rgba[i01 + 2] ?? 255) * w01 + (rgba[i11 + 2] ?? 255) * w11);
      out[outIdx + 3] = 255;
    }
  }

  return { rgba: out, appliedAngleDeg: angleDeg };
}

/**
 * Maps a bounding box from deskewed pixel space back into the original tilted page space.
 */
export function unrotateBoxToPage(box: PixelBox, width: number, height: number, appliedAngleDeg: number): PixelBox {
  if (appliedAngleDeg === 0) return box;

  const cx = width * 0.5;
  const cy = height * 0.5;
  const theta = (appliedAngleDeg * Math.PI) / 180;
  const cos = Math.cos(theta);
  const sin = Math.sin(theta);

  const corners: [number, number][] = [
    [box.x0, box.y0],
    [box.x1, box.y0],
    [box.x1, box.y1],
    [box.x0, box.y1],
  ];

  let minX = width;
  let minY = height;
  let maxX = 0;
  let maxY = 0;
  for (const [px, py] of corners) {
    const rx = px - cx;
    const ry = py - cy;
    const ox = cx + rx * cos - ry * sin;
    const oy = cy + rx * sin + ry * cos;
    if (ox < minX) minX = ox;
    if (ox > maxX) maxX = ox;
    if (oy < minY) minY = oy;
    if (oy > maxY) maxY = oy;
  }

  const clampedX0 = Math.max(0, Math.min(width, minX));
  const clampedY0 = Math.max(0, Math.min(height, minY));
  const clampedX1 = Math.max(clampedX0, Math.min(width, maxX));
  const clampedY1 = Math.max(clampedY0, Math.min(height, maxY));
  return { x0: clampedX0, y0: clampedY0, x1: clampedX1, y1: clampedY1 };
}

export function resizeRgbaBilinear(
  src: Uint8ClampedArray,
  srcW: number,
  srcH: number,
  dstW: number,
  dstH: number,
): Uint8ClampedArray {
  const dst = new Uint8ClampedArray(dstW * dstH * 4);
  const scaleX = srcW / dstW;
  const scaleY = srcH / dstH;
  for (let y = 0; y < dstH; y++) {
    const sy = Math.min(srcH - 1, Math.max(0, (y + 0.5) * scaleY - 0.5));
    const y0 = Math.max(0, Math.floor(sy));
    const y1 = Math.min(srcH - 1, y0 + 1);
    const fy = Math.max(0, sy - y0);
    for (let x = 0; x < dstW; x++) {
      const sx = Math.min(srcW - 1, Math.max(0, (x + 0.5) * scaleX - 0.5));
      const x0 = Math.max(0, Math.floor(sx));
      const x1 = Math.min(srcW - 1, x0 + 1);
      const fx = Math.max(0, sx - x0);

      const i00 = (y0 * srcW + x0) * 4;
      const i10 = (y0 * srcW + x1) * 4;
      const i01 = (y1 * srcW + x0) * 4;
      const i11 = (y1 * srcW + x1) * 4;
      const outIdx = (y * dstW + x) * 4;

      const w00 = (1 - fx) * (1 - fy);
      const w10 = fx * (1 - fy);
      const w01 = (1 - fx) * fy;
      const w11 = fx * fy;

      dst[outIdx] = (src[i00] ?? 255) * w00 + (src[i10] ?? 255) * w10 + (src[i01] ?? 255) * w01 + (src[i11] ?? 255) * w11;
      dst[outIdx + 1] = (src[i00 + 1] ?? 255) * w00 + (src[i10 + 1] ?? 255) * w10 + (src[i01 + 1] ?? 255) * w01 + (src[i11 + 1] ?? 255) * w11;
      dst[outIdx + 2] = (src[i00 + 2] ?? 255) * w00 + (src[i10 + 2] ?? 255) * w10 + (src[i01 + 2] ?? 255) * w01 + (src[i11 + 2] ?? 255) * w11;
      dst[outIdx + 3] = 255;
    }
  }
  return dst;
}

export interface DetTensorInput {
  data: Float32Array;
  dims: [1, 3, number, number];
  dstW: number;
  dstH: number;
  scaleX: number;
  scaleY: number;
}

export function buildDetInput(
  rgba: Uint8ClampedArray,
  srcW: number,
  srcH: number,
  maxSide: number = DET_MAX_SIDE,
): DetTensorInput {
  const longest = Math.max(srcW, srcH, 1);
  const ratio = longest > maxSide ? maxSide / longest : 1.0;
  const maxAligned = Math.max(32, Math.floor(maxSide / 32) * 32);
  const dstW = Math.min(maxAligned, Math.max(32, Math.round((srcW * ratio) / 32) * 32));
  const dstH = Math.min(maxAligned, Math.max(32, Math.round((srcH * ratio) / 32) * 32));
  const resized = resizeRgbaBilinear(rgba, srcW, srcH, dstW, dstH);

  const plane = dstW * dstH;
  const data = new Float32Array(3 * plane);
  // Paddle DBNet normalization: BGR channel order, mean [0.485, 0.456, 0.406], std [0.229, 0.224, 0.225]
  for (let i = 0; i < plane; i++) {
    const p = i * 4;
    const r = (resized[p] ?? 255) / 255.0;
    const g = (resized[p + 1] ?? 255) / 255.0;
    const b = (resized[p + 2] ?? 255) / 255.0;
    data[i] = (b - 0.485) / 0.229;
    data[plane + i] = (g - 0.456) / 0.224;
    data[2 * plane + i] = (r - 0.406) / 0.225;
  }

  return {
    data,
    dims: [1, 3, dstH, dstW],
    dstW,
    dstH,
    scaleX: srcW / dstW,
    scaleY: srcH / dstH,
  };
}

export function extractDbBoxes(
  probMap: ArrayLike<number>,
  w: number,
  h: number,
  scaleX: number,
  scaleY: number,
  srcW: number,
  srcH: number,
): DbBox[] {
  const thresh = 0.28;
  const boxThresh = 0.48;
  const unclipRatio = 1.6;

  const mask = new Uint8Array(w * h);
  for (let i = 0; i < w * h; i++) {
    if ((probMap[i] ?? 0) > thresh) mask[i] = 1;
  }

  const visited = new Uint8Array(w * h);
  const queue = new Int32Array(w * h);
  const boxes: DbBox[] = [];

  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const startIdx = y * w + x;
      if (!mask[startIdx] || visited[startIdx]) continue;

      let head = 0;
      let tail = 0;
      queue[tail++] = startIdx;
      visited[startIdx] = 1;

      let minX = x;
      let maxX = x;
      let minY = y;
      let maxY = y;
      let probSum = 0;
      let area = 0;

      while (head < tail) {
        const idx = queue[head++]!;
        const cx = idx % w;
        const cy = (idx / w) | 0;
        if (cx < minX) minX = cx;
        if (cx > maxX) maxX = cx;
        if (cy < minY) minY = cy;
        if (cy > maxY) maxY = cy;
        probSum += probMap[idx] ?? 0;
        area += 1;

        if (cx > 0) {
          const n = idx - 1;
          if (mask[n] && !visited[n]) {
            visited[n] = 1;
            queue[tail++] = n;
          }
        }
        if (cx + 1 < w) {
          const n = idx + 1;
          if (mask[n] && !visited[n]) {
            visited[n] = 1;
            queue[tail++] = n;
          }
        }
        if (cy > 0) {
          const n = idx - w;
          if (mask[n] && !visited[n]) {
            visited[n] = 1;
            queue[tail++] = n;
          }
        }
        if (cy + 1 < h) {
          const n = idx + w;
          if (mask[n] && !visited[n]) {
            visited[n] = 1;
            queue[tail++] = n;
          }
        }
      }

      const bw = maxX - minX + 1;
      const bh = maxY - minY + 1;
      const meanProb = probSum / area;
      if (area < 4 || Math.min(bw, bh) < 2 || meanProb < boxThresh) continue;

      const unclip = (bw * bh * unclipRatio) / (2 * (bw + bh));
      const padX = Math.min(unclip * 0.9, bh * 0.85);
      const padY = Math.min(unclip * 0.85, bh * 0.7);

      const x0 = Math.max(0, Math.floor((minX - padX) * scaleX) - 2);
      const y0 = Math.max(0, Math.floor((minY - padY) * scaleY) - 1);
      const x1 = Math.min(srcW, Math.ceil((maxX + 1 + padX) * scaleX) + 2);
      const y1 = Math.min(srcH, Math.ceil((maxY + 1 + padY) * scaleY) + 1);
      if (x1 - x0 < 6 || y1 - y0 < 6) continue;
      boxes.push({ x0, y0, x1, y1, detScore: meanProb });
    }
  }

  boxes.sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0);
  return boxes;
}

export function cropRgba(src: Uint8ClampedArray, srcW: number, box: PixelBox): { rgba: Uint8ClampedArray; w: number; h: number } {
  const x0 = Math.max(0, Math.floor(box.x0));
  const y0 = Math.max(0, Math.floor(box.y0));
  const x1 = Math.max(x0 + 1, Math.ceil(box.x1));
  const y1 = Math.max(y0 + 1, Math.ceil(box.y1));
  const cw = x1 - x0;
  const ch = y1 - y0;
  const out = new Uint8ClampedArray(cw * ch * 4);
  for (let y = 0; y < ch; y++) {
    const srcStart = ((y0 + y) * srcW + x0) * 4;
    out.set(src.subarray(srcStart, srcStart + cw * 4), y * cw * 4);
  }
  return { rgba: out, w: cw, h: ch };
}

export interface RecBatchInput {
  data: Float32Array;
  dims: [number, 3, 48, number];
  maxW: number;
  resizedWidths: number[];
}

export function buildRecBatchInput(
  rgba: Uint8ClampedArray,
  srcW: number,
  boxes: PixelBox[],
  maxRecWidth: number = MAX_REC_WIDTH,
): RecBatchInput {
  const targetH = 48;
  const resizedWidths = boxes.map((box) => {
    const cw = Math.max(1, Math.ceil(box.x1) - Math.floor(box.x0));
    const ch = Math.max(1, Math.ceil(box.y1) - Math.floor(box.y0));
    return Math.min(maxRecWidth, Math.max(8, Math.round((cw * targetH) / ch)));
  });

  const maxRawW = resizedWidths.reduce((m, w) => (w > m ? w : m), 8);
  const maxW = Math.min(maxRecWidth, Math.max(8, Math.ceil(maxRawW / 8) * 8));
  const plane = targetH * maxW;
  const data = new Float32Array(boxes.length * 3 * plane); // right-padding remains 0.0

  for (let bi = 0; bi < boxes.length; bi++) {
    const box = boxes[bi]!;
    const rw = resizedWidths[bi]!;
    const crop = cropRgba(rgba, srcW, box);
    const resized = resizeRgbaBilinear(crop.rgba, crop.w, crop.h, rw, targetH);
    const baseOffset = bi * 3 * plane;

    for (let y = 0; y < targetH; y++) {
      for (let x = 0; x < rw; x++) {
        const p = (y * rw + x) * 4;
        const idxOut = y * maxW + x;
        const r = (resized[p] ?? 255) / 255.0;
        const g = (resized[p + 1] ?? 255) / 255.0;
        const b = (resized[p + 2] ?? 255) / 255.0;
        // Paddle CRNN normalization: BGR, (v/255 - 0.5) / 0.5
        data[baseOffset + idxOut] = (b - 0.5) / 0.5;
        data[baseOffset + plane + idxOut] = (g - 0.5) / 0.5;
        data[baseOffset + 2 * plane + idxOut] = (r - 0.5) / 0.5;
      }
    }
  }

  return {
    data,
    dims: [boxes.length, 3, targetH, maxW],
    maxW,
    resizedWidths,
  };
}

export function parseVocabDict(dictText: string): string[] {
  const nonEmptyLines = dictText.split(/\r?\n/).filter((line) => line.length > 0);
  // PP-OCR CTC index convention: 0 = blank, 1..=N = dict lines, N+1 = trailing space ' '
  return ['', ...nonEmptyLines, ' '];
}

export function decodeCtcRow(
  rowData: ArrayLike<number>,
  steps: number,
  numClasses: number,
  vocab: string[],
): { text: string; confidence: number } {
  let prev = -1;
  let text = '';
  let scoreSum = 0;
  let charCount = 0;

  for (let t = 0; t < steps; t++) {
    const offset = t * numClasses;
    let bestIdx = 0;
    let bestVal = rowData[offset] ?? 0;
    for (let c = 1; c < numClasses; c++) {
      const v = rowData[offset + c] ?? -Infinity;
      if (v > bestVal) {
        bestVal = v;
        bestIdx = c;
      }
    }

    if (bestIdx !== 0 && bestIdx !== prev) {
      const ch = vocab[bestIdx];
      if (ch !== undefined) {
        text += ch;
        let prob = bestVal;
        if (prob < 0 || prob > 1.0001) {
          let sumExp = 0;
          for (let c = 0; c < numClasses; c++) {
            sumExp += Math.exp((rowData[offset + c] ?? bestVal) - bestVal);
          }
          prob = 1 / Math.max(1, sumExp);
        }
        scoreSum += prob;
        charCount += 1;
      }
    }
    prev = bestIdx;
  }

  return {
    text: text.trim(),
    confidence: charCount > 0 ? scoreSum / charCount : 0,
  };
}
