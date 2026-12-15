import { describe, expect, it } from 'vitest';
import {
  DET_MAX_SIDE,
  MAX_REC_WIDTH,
  buildDetInput,
  buildRecBatchInput,
  decodeCtcRow,
  deskewRgba,
  estimateSkewAngleDeg,
  parseVocabDict,
  rgbaToLuma,
  unrotateBoxToPage,
} from '../../src/producer/pdf-ocr-preprocess';

function makeTiltedTextBitmap(width: number, height: number, tiltDeg: number): Uint8ClampedArray {
  const rgba = new Uint8ClampedArray(width * height * 4);
  rgba.fill(255); // white background, alpha 255

  const cx = width * 0.5;
  const cy = height * 0.5;
  const theta = (tiltDeg * Math.PI) / 180;
  const cos = Math.cos(theta);
  const sin = Math.sin(theta);

  // Draw crisp synthetic "text lines" rotated clockwise by tiltDeg around center
  const rowStartY = Math.floor(height * 0.2);
  const rowEndY = Math.floor(height * 0.8);
  for (let rowY = rowStartY; rowY < rowEndY; rowY += 28) {
    for (let lx = Math.floor(width * 0.16); lx < Math.floor(width * 0.84); lx++) {
      // Periodic word/letter gaps so projection resembles real horizontal text
      if (lx % 22 > 16 || lx % 5 === 4) continue;
      for (let dy = 0; dy < 7; dy++) {
        const y0 = rowY + dy;
        const rx = Math.round(cx + (lx - cx) * cos - (y0 - cy) * sin);
        const ry = Math.round(cy + (lx - cx) * sin + (y0 - cy) * cos);
        if (rx >= 0 && rx < width && ry >= 0 && ry < height) {
          const p = (ry * width + rx) * 4;
          rgba[p] = 15;
          rgba[p + 1] = 15;
          rgba[p + 2] = 15;
          rgba[p + 3] = 255;
        }
      }
    }
  }
  return rgba;
}

describe('OCR preprocessing & postprocessing helpers', () => {
  it('estimateSkewAngleDeg recovers +2.5° and -2.5° skew within ±0.5°', () => {
    const posRgba = makeTiltedTextBitmap(600, 800, 2.5);
    const posAngle = estimateSkewAngleDeg(rgbaToLuma(posRgba, 600, 800), 600, 800);
    expect(Math.abs(posAngle - 2.5)).toBeLessThanOrEqual(0.5);

    const negRgba = makeTiltedTextBitmap(600, 800, -2.5);
    const negAngle = estimateSkewAngleDeg(rgbaToLuma(negRgba, 600, 800), 600, 800);
    expect(Math.abs(negAngle - -2.5)).toBeLessThanOrEqual(0.5);
  });

  it('deskewRgba skips rotation below 0.75° and levels >= 0.75° skew cleanly', () => {
    const nearlyLevel = makeTiltedTextBitmap(600, 800, 0.25);
    const skipped = deskewRgba(nearlyLevel, 600, 800, 0.25);
    expect(skipped.appliedAngleDeg).toBe(0);
    expect(skipped.rgba).toEqual(nearlyLevel);

    const tilted = makeTiltedTextBitmap(600, 800, 2.5);
    const detected = estimateSkewAngleDeg(rgbaToLuma(tilted, 600, 800), 600, 800);
    const leveled = deskewRgba(tilted, 600, 800, detected);
    expect(leveled.appliedAngleDeg).toBeCloseTo(detected, 3);

    const residualSkew = estimateSkewAngleDeg(rgbaToLuma(leveled.rgba, 600, 800), 600, 800);
    expect(Math.abs(residualSkew)).toBeLessThan(0.5);
  });

  it('buildDetInput normalizes in BGR order, clamps longest side <= 960, and rounds dims to multiples of 32', () => {
    // 2550 x 3300 -> longest 3300 clamps to 960; scale ratio ~0.2909 -> 742x960 -> rounded multiple of 32: 736x960
    const rgba = new Uint8ClampedArray(1200 * 1600 * 4);
    for (let i = 0; i < 1200 * 1600; i++) {
      const p = i * 4;
      rgba[p] = 255; // R
      rgba[p + 1] = 128; // G
      rgba[p + 2] = 0; // B
      rgba[p + 3] = 255;
    }

    const det = buildDetInput(rgba, 1200, 1600, DET_MAX_SIDE);
    expect(det.dstW % 32).toBe(0);
    expect(det.dstH % 32).toBe(0);
    expect(Math.max(det.dstW, det.dstH)).toBeLessThanOrEqual(960);

    const plane = det.dstW * det.dstH;
    // Plane 0 = B (0.0 -> (0 - 0.485)/0.229), Plane 2 = R (1.0 -> (1 - 0.406)/0.225)
    expect(det.data[0]).toBeCloseTo((0.0 - 0.485) / 0.229, 3);
    expect(det.data[plane]).toBeCloseTo((128 / 255 - 0.456) / 0.224, 2);
    expect(det.data[2 * plane]).toBeCloseTo((1.0 - 0.406) / 0.225, 3);
  });

  it('buildRecBatchInput uses BGR [-1, 1] norm and preserves wide 8pt footnote crops up to MAX_REC_WIDTH = 4096', () => {
    expect(MAX_REC_WIDTH).toBe(4096);

    const wideW = 2400;
    const wideH = 32;
    const rgba = new Uint8ClampedArray(wideW * wideH * 4);
    for (let i = 0; i < wideW * wideH; i++) {
      const p = i * 4;
      rgba[p] = 255; // R -> +1.0
      rgba[p + 1] = 0; // G -> -1.0
      rgba[p + 2] = 255; // B -> +1.0
      rgba[p + 3] = 255;
    }

    // 2400 * 48 / 32 = 3600 (< 4096, never capped at 320/640!)
    const wideBatch = buildRecBatchInput(rgba, wideW, [
      { x0: 0, y0: 0, x1: wideW, y1: wideH },
      { x0: 0, y0: 0, x1: wideW, y1: 12 }, // ultra-wide 4000*48/12 > 4096 -> clamped to 4096
    ]);

    expect(wideBatch.resizedWidths).toEqual([3600, 4096]);
    expect(wideBatch.maxW).toBe(4096);
    expect(wideBatch.maxW % 8).toBe(0);

    const plane = 48 * wideBatch.maxW;
    // BGR normalization for item 0 (index 0) at x=0,y=0: B=255 -> +1, G=0 -> -1, R=255 -> +1
    expect(wideBatch.data[0]).toBeCloseTo(1.0, 4);
    expect(wideBatch.data[plane]).toBeCloseTo(-1.0, 4);
    expect(wideBatch.data[2 * plane]).toBeCloseTo(1.0, 4);
  });

  it('decodeCtcRow & parseVocabDict collapse repeats/blanks and handle logits', () => {
    const vocab = parseVocabDict('A\nB\nC\n');
    // index 0 = blank, 1 = 'A', 2 = 'B', 3 = 'C', 4 = ' '
    expect(vocab).toEqual(['', 'A', 'B', 'C', ' ']);

    const numClasses = vocab.length;
    const steps = 6;
    // Sequence indices: 1 ('A'), 1 ('A' dup collapsed), 0 (blank), 4 (' '), 2 ('B'), 3 ('C')
    const seq = [1, 1, 0, 4, 2, 3];
    const row = new Float32Array(steps * numClasses);
    for (let t = 0; t < steps; t++) {
      for (let c = 0; c < numClasses; c++) {
        row[t * numClasses + c] = c === seq[t] ? 5.0 : -5.0; // logits
      }
    }

    const decoded = decodeCtcRow(row, steps, numClasses, vocab);
    expect(decoded.text).toBe('A BC');
    expect(decoded.confidence).toBeGreaterThan(0.95);
  });

  it('unrotateBoxToPage maps a deskewed box back into tilted page pixel bounds', () => {
    const noop = unrotateBoxToPage({ x0: 100, y0: 200, x1: 300, y1: 230 }, 1000, 1000, 0);
    expect(noop).toEqual({ x0: 100, y0: 200, x1: 300, y1: 230 });

    // A horizontal box on the right half of a +5° clockwise-skewed page deskewed back by -5°
    // belongs at slightly larger y on the right side of the original tilted image.
    const mapped = unrotateBoxToPage({ x0: 700, y0: 490, x1: 900, y1: 510 }, 1000, 1000, 5.0);
    expect(mapped.y1).toBeGreaterThan(510);
    expect(mapped.x1).toBeGreaterThanOrEqual(mapped.x0);
  });
});
