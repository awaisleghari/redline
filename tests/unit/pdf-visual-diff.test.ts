import { describe, expect, it, vi } from 'vitest';
import type { RenderedPdfPage } from '../../src/app/pdf-raster';
import { computeStreamingVisualDiff } from '../../src/app/pdf-visual-diff';
import type { OcrPageInput, PdfAnalysis, PdfCompareOutput } from '../../src/producer/pdf-protocol';

const EMPTY_PDF = new Uint8Array([0x25, 0x50, 0x44, 0x46]);

function makeRgbaFrame(
  page: number,
  width: number,
  height: number,
  draw?: (paintRect: (x: number, y: number, w: number, h: number, luma?: number) => void) => void,
): RenderedPdfPage {
  const rgba = new Uint8ClampedArray(width * height * 4);
  rgba.fill(255);
  const paintRect = (x: number, y: number, w: number, h: number, luma = 0): void => {
    const x0 = Math.max(0, Math.round(x));
    const y0 = Math.max(0, Math.round(y));
    const x1 = Math.min(width, Math.round(x + w));
    const y1 = Math.min(height, Math.round(y + h));
    for (let py = y0; py < y1; py++) {
      for (let px = x0; px < x1; px++) {
        const idx = (py * width + px) * 4;
        rgba[idx] = luma;
        rgba[idx + 1] = luma;
        rgba[idx + 2] = luma;
        rgba[idx + 3] = 255;
      }
    }
  };
  draw?.(paintRect);
  return {
    page,
    width,
    height,
    pdfWidthPt: 612,
    pdfHeightPt: 792,
    rgba,
  };
}

function baseAnalysis(overrides: Partial<PdfAnalysis> = {}): PdfAnalysis {
  return {
    doc: {
      source_kind: 'Pdf',
      page_count: 1,
      body_blocks: [],
      footnote_blocks: [],
      stripped_margins: 0,
      raw_tokens: 0,
    },
    pages_needing_ocr: [],
    visual_fingerprints: [{ page: 1, digest: 'same-digest', has_raster_or_vector: false }],
    has_tr3_pages: false,
    table_pages: [],
    multi_column_pages: [],
    ...overrides,
  };
}

function baseDiff(pageCount = 1): PdfCompareOutput {
  return {
    orig_tokens: 0,
    mod_tokens: 0,
    body_hunks: [],
    footnote_hunks: [],
    counts: { insertions: 0, deletions: 0, moves: 0 },
    page_map: Array.from({ length: pageCount }, (_, i) => ({
      orig_page: i + 1,
      mod_page: i + 1,
      kind: 'matched' as const,
    })),
    body_blocks: [],
    footnote_blocks: [],
  };
}

describe('computeStreamingVisualDiff (PR D Task 9)', () => {
  it('skips_identical_fingerprint_pure_text_pairs_with_zero_rasterizer_calls', async () => {
    const rasterizeSpy = vi.fn(async function* () {
      yield makeRgbaFrame(1, 200, 260);
    });

    const result = await computeStreamingVisualDiff(
      EMPTY_PDF,
      EMPTY_PDF,
      baseAnalysis(),
      baseAnalysis(),
      baseDiff(1),
      { rasterize: rasterizeSpy },
    );

    expect(rasterizeSpy).not.toHaveBeenCalled();
    expect(result.boxes).toEqual([]);
    expect(result.auditedPairs).toEqual([]);
  });

  it('suppresses_moved_text_reflow_while_detecting_added_signature_despite_4px_offset', async () => {
    // Frame scale: 612pt -> 1224px (2.0 px per pt), 792pt -> 1584px (2.0 px per pt)
    // Shared border/logo anchor shifted by (+4, +4) on modified so integer aligner locks onto (+4, +4),
    // moved text block shifts down by 60pt, and a new dark signature block is added at (300pt, 420pt).
    const origAnalysis = baseAnalysis({
      visual_fingerprints: [{ page: 1, digest: 'fp-a', has_raster_or_vector: true }],
      doc: {
        source_kind: 'Pdf',
        page_count: 1,
        body_blocks: [
          {
            id: 1,
            kind: 'Paragraph',
            page: 1,
            tokens: [
              {
                raw: 'Agreement',
                norm: 'agreement',
                page: 1,
                x: 80,
                y: 120,
                w: 140,
                h: 16,
                font_size: 12,
                bold: false,
                italic: false,
                caps: false,
                source: 'NativePdf',
                confidence: 1,
              },
            ],
          },
        ],
        footnote_blocks: [],
        stripped_margins: 0,
        raw_tokens: 1,
      },
    });

    const modAnalysis = baseAnalysis({
      visual_fingerprints: [{ page: 1, digest: 'fp-b', has_raster_or_vector: true }],
      doc: {
        source_kind: 'Pdf',
        page_count: 1,
        body_blocks: [
          {
            id: 1,
            kind: 'Paragraph',
            page: 1,
            tokens: [
              {
                raw: 'Agreement',
                norm: 'agreement',
                page: 1,
                x: 80,
                y: 180,
                w: 140,
                h: 16,
                font_size: 12,
                bold: false,
                italic: false,
                caps: false,
                source: 'NativePdf',
                confidence: 1,
              },
            ],
          },
        ],
        footnote_blocks: [],
        stripped_margins: 0,
        raw_tokens: 1,
      },
    });

    const origFrame = makeRgbaFrame(1, 1224, 1584, (paint) => {
      // Static corner logo frame on both pages (shifted +4,+4 in mod)
      paint(80, 60, 120, 30, 10);
      paint(1000, 1460, 120, 30, 10);
      // Reflowed text in original position (80pt..220pt, 120pt..136pt => px *2)
      paint(160, 240, 280, 32, 20);
    });

    const modFrame = makeRgbaFrame(1, 1224, 1584, (paint) => {
      // Static corner anchors shifted (+4, +4)
      paint(84, 64, 120, 30, 10);
      paint(1004, 1464, 120, 30, 10);
      // Same text moved down + shifted by 4px
      paint(164, 364, 280, 32, 20);
      // Added wet-ink signature patch at px (~600..740, ~840..880) => pt (~300..370, ~420..440)
      paint(600, 840, 140, 8, 15);
      paint(620, 848, 8, 28, 15);
      paint(680, 848, 8, 28, 15);
    });

    const progressUpdates: number[] = [];
    const rasterize = vi.fn(async function* (bytes: Uint8Array, pageNumbers: number[]) {
      expect(pageNumbers).toEqual([1]);
      yield bytes[0] === 1 ? origFrame : modFrame;
    });

    const res = await computeStreamingVisualDiff(
      new Uint8Array([1]),
      new Uint8Array([2]),
      origAnalysis,
      modAnalysis,
      baseDiff(1),
      {
        rasterize,
        onProgress: (p) => progressUpdates.push(p.completed),
      },
    );

    expect(progressUpdates).toEqual([1]);
    expect(res.auditedPairs).toEqual([{ origPage: 1, modPage: 1, kind: 'matched' }]);
    // Text reflow at y=120pt and y=180pt must be suppressed; only the signature patch around y~420pt remains.
    expect(res.boxes.length).toBeGreaterThanOrEqual(1);
    for (const box of res.boxes) {
      expect(box.bbox.x).toBeGreaterThanOrEqual(270);
      expect(box.bbox.y).toBeGreaterThanOrEqual(390);
      expect(box.bbox.y).toBeLessThanOrEqual(460);
    }
  });

  it('handles_signatures_only_ocr_pair_with_zero_text_changes_and_honors_AbortSignal', async () => {
    const origAnalysis = baseAnalysis({
      visual_fingerprints: [{ page: 1, digest: 'same', has_raster_or_vector: true }],
      pages_needing_ocr: [{ page: 1, reasons: ['scanned'] }],
    });
    const modAnalysis = baseAnalysis({
      visual_fingerprints: [{ page: 1, digest: 'same', has_raster_or_vector: true }],
      pages_needing_ocr: [{ page: 1, reasons: ['scanned'] }],
    });

    const ocrOrig: OcrPageInput[] = [{ page: 1, width_pt: 612, height_pt: 792, lines: [] }];
    const ocrMod: OcrPageInput[] = [{ page: 1, width_pt: 612, height_pt: 792, lines: [] }];

    const frameA = makeRgbaFrame(1, 612, 792);
    const frameB = makeRgbaFrame(1, 612, 792, (paint) => {
      paint(220, 500, 120, 24, 15);
    });

    const res = await computeStreamingVisualDiff(
      new Uint8Array([1]),
      new Uint8Array([2]),
      origAnalysis,
      modAnalysis,
      baseDiff(1),
      {
        origOcrPages: ocrOrig,
        modOcrPages: ocrMod,
        rasterize: async function* (bytes) {
          yield bytes[0] === 1 ? frameA : frameB;
        },
      },
    );

    expect(res.boxes.length).toBeGreaterThanOrEqual(1);
    expect(res.boxes[0]!.orig_page).toBe(1);
    expect(res.boxes[0]!.mod_page).toBe(1);
    expect(res.boxes[0]!.bbox.x).toBeGreaterThanOrEqual(0);
    expect(res.boxes[0]!.bbox.y).toBeGreaterThanOrEqual(0);
    expect(res.boxes[0]!.bbox.x + res.boxes[0]!.bbox.w).toBeLessThanOrEqual(612);
    expect(res.boxes[0]!.bbox.y + res.boxes[0]!.bbox.h).toBeLessThanOrEqual(792);

    const controller = new AbortController();
    controller.abort();
    await expect(
      computeStreamingVisualDiff(
        new Uint8Array([1]),
        new Uint8Array([2]),
        origAnalysis,
        modAnalysis,
        baseDiff(1),
        undefined,
        controller.signal,
      ),
    ).rejects.toMatchObject({ name: 'AbortError' });
  });

  it('streams_all_candidate_pages_in_one_rasterize_call_per_pdf_side', async () => {
    const origAnalysis = baseAnalysis({
      doc: {
        source_kind: 'Pdf',
        page_count: 2,
        body_blocks: [],
        footnote_blocks: [],
        stripped_margins: 0,
        raw_tokens: 0,
      },
      visual_fingerprints: [
        { page: 1, digest: 'orig-1', has_raster_or_vector: true },
        { page: 2, digest: 'orig-2', has_raster_or_vector: true },
      ],
    });
    const modAnalysis = baseAnalysis({
      doc: {
        source_kind: 'Pdf',
        page_count: 2,
        body_blocks: [],
        footnote_blocks: [],
        stripped_margins: 0,
        raw_tokens: 0,
      },
      visual_fingerprints: [
        { page: 1, digest: 'mod-1', has_raster_or_vector: true },
        { page: 2, digest: 'mod-2', has_raster_or_vector: true },
      ],
    });
    const diff: PdfCompareOutput = {
      ...baseDiff(2),
      page_map: [
        { orig_page: 1, mod_page: 1, kind: 'matched' },
        { orig_page: 2, mod_page: 2, kind: 'matched' },
      ],
    };

    const calls: { side: number; pages: number[] }[] = [];
    const rasterize = vi.fn(async function* (bytes: Uint8Array, pageNumbers: number[]) {
      calls.push({ side: bytes[0]!, pages: pageNumbers });
      for (const p of pageNumbers) {
        yield makeRgbaFrame(p, 612, 792, (paint) => {
          if (bytes[0] === 2) paint(180, 420, 90, 24, 15);
        });
      }
    });

    const res = await computeStreamingVisualDiff(
      new Uint8Array([1]),
      new Uint8Array([2]),
      origAnalysis,
      modAnalysis,
      diff,
      { rasterize },
    );

    expect(calls).toEqual([
      { side: 1, pages: [1, 2] },
      { side: 2, pages: [1, 2] },
    ]);
    expect(res.auditedPairs).toHaveLength(2);
    expect(res.boxes.length).toBeGreaterThanOrEqual(2);
  });
});
