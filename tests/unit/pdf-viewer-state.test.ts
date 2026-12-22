import { describe, expect, it, vi } from 'vitest';
import {
  MAX_CACHED_CANVASES,
  CanvasLruCache,
  buildOriginalViewPlan,
  defaultVisualDiffEnabled,
  resolvePhase1Banner,
  resolvePhase1ExportAvailability,
} from '../../src/app/pdf-original-view';
import { linkStops, type OriginalStop } from '../../src/app/pdf-viewer-state';
import type { PdfCompareOutput, VisualDiffBox } from '../../src/producer/pdf-protocol';

function emptyDiff(pageCount = 5): PdfCompareOutput {
  return {
    orig_tokens: 100,
    mod_tokens: 100,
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

describe('Dual Viewer state, LRU cache & visual-diff navigation (PR D Task 11)', () => {
  it('CanvasLruCache_evicts_oldest_entries_beyond_MAX_CACHED_CANVASES_12', () => {
    expect(MAX_CACHED_CANVASES).toBe(12);
    const evicted: number[] = [];
    const cache = new CanvasLruCache<number, { id: number }>(MAX_CACHED_CANVASES, (k) => {
      evicted.push(k);
    });

    for (let p = 1; p <= 12; p++) {
      cache.set(p, { id: p });
    }
    expect(cache.size).toBe(12);
    expect(evicted).toEqual([]);

    // Touch page 1 so page 2 becomes LRU
    expect(cache.get(1)?.id).toBe(1);

    cache.set(13, { id: 13 });
    expect(cache.size).toBe(12);
    expect(cache.has(2)).toBe(false);
    expect(cache.has(1)).toBe(true);
    expect(cache.has(13)).toBe(true);
    expect(evicted).toEqual([2]);
  });

  it('defaultVisualDiffEnabled_always_returns_false_after_visual_diff_ui_removal', () => {
    expect(defaultVisualDiffEnabled('pdf-pdf', 2)).toBe(false);
    expect(defaultVisualDiffEnabled('pdf-pdf', 0)).toBe(false);
    expect(defaultVisualDiffEnabled('word-pdf', 2)).toBe(false);
    expect(defaultVisualDiffEnabled('docx-docx', 2)).toBe(false);
  });

  it('buildOriginalViewPlan_steps_onto_visual_only_pages_when_textChanges_is_0', () => {
    const diff = emptyDiff(50);
    const visualBoxes: VisualDiffBox[] = [
      {
        orig_page: 25,
        mod_page: 25,
        bbox: { x: 180, y: 520, w: 150, h: 42 },
        changed_pixel_count: 850,
      },
    ];

    const withVisualOn = buildOriginalViewPlan(diff, visualBoxes, 'pdf-pdf', true);
    expect(withVisualOn.changedPairIndices).toEqual([24]); // 0-based index for page 25
    expect(withVisualOn.stops).toHaveLength(1);
    expect(withVisualOn.stops[0]).toMatchObject({
      pairIndex: 24,
      kind: 'visual',
      modPage: 25,
      origPage: 25,
    });

    const withVisualOff = buildOriginalViewPlan(diff, visualBoxes, 'pdf-pdf', false);
    expect(withVisualOff.changedPairIndices).toEqual([]);
    expect(withVisualOff.stops).toEqual([]);
  });

  it('resolvePhase1Banner_returns_ocr_nudge_messages_only_when_ocrPageCount_is_positive', () => {
    expect(resolvePhase1Banner({ textChanges: 0, visualCount: 2, ocrPageCount: 1 })).toContain(
      '1 scanned page was read with offline OCR',
    );
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 0, ocrPageCount: 3 })).toContain(
      '3 scanned pages were read with offline OCR',
    );
    expect(resolvePhase1Banner({ textChanges: 0, visualCount: 0, ocrPageCount: 3 })).toContain(
      '3 scanned pages were read with offline OCR',
    );
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 2, ocrPageCount: 0 })).toBeUndefined();
    expect(resolvePhase1Banner({ textChanges: 0, visualCount: 2, ocrPageCount: 0 })).toBeUndefined();
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 0, ocrPageCount: 0 })).toBeUndefined();
  });

  it('resolvePhase1ExportAvailability_gates_annotated_to_OCR_PDFs_and_disables_changed_pages_on_0_changes', () => {
    const digital = resolvePhase1ExportAvailability({
      hasChanges: true,
      visualCount: 0,
      hasOcr: false,
      hasStaticDocx: true,
      hasFlowingPdf: true,
    });
    expect(digital['pdf']).toEqual({ enabled: true });
    expect(digital['static']).toEqual({ enabled: true });
    expect(digital['pdf-changed']).toEqual({ enabled: true });
    expect(digital['pdf-annotated']).toEqual({
      enabled: false,
      reason: 'Only used for scanned/OCR PDFs',
    });

    const ocrNoChanges = resolvePhase1ExportAvailability({
      hasChanges: false,
      visualCount: 1,
      hasOcr: true,
      hasStaticDocx: true,
      hasFlowingPdf: true,
    });
    expect(ocrNoChanges['pdf']).toEqual({ enabled: true });
    expect(ocrNoChanges['static']).toEqual({ enabled: true });
    expect(ocrNoChanges['pdf-annotated']).toEqual({ enabled: true });
    expect(ocrNoChanges['pdf-changed']).toEqual({
      enabled: false,
      reason: 'Not offered: the redline has no changes',
    });

    const cb = vi.fn();
    cb();
    expect(cb).toHaveBeenCalledTimes(1);
  });

  it('assigns_distinct_hunkIndex_and_visualIndex_to_same_line_stops_without_collision', () => {
    const diff: PdfCompareOutput = {
      ...emptyDiff(1),
      body_blocks: [
        {
          id: 1,
          stream: 'body',
          kind: 'Paragraph',
          hunks: [
            {
              stream: 'body',
              op: 'delete',
              text: 'first',
              normalized: 'first',
              token_count: 1,
              orig_boxes: [{ page: 1, x: 72, y: 140, w: 40, h: 12 }],
              mod_boxes: [],
            },
            {
              stream: 'body',
              op: 'insert',
              text: 'second',
              normalized: 'second',
              token_count: 1,
              orig_boxes: [],
              mod_boxes: [{ page: 1, x: 180, y: 142, w: 45, h: 12 }],
            },
          ],
        },
      ],
    };
    const visualBoxes: VisualDiffBox[] = [
      { orig_page: 1, mod_page: 1, bbox: { x: 80, y: 500, w: 60, h: 20 }, changed_pixel_count: 150 },
      { orig_page: 1, mod_page: 1, bbox: { x: 320, y: 502, w: 60, h: 20 }, changed_pixel_count: 150 },
    ];

    const plan = buildOriginalViewPlan(diff, visualBoxes, 'pdf-pdf', true);
    expect(plan.stops).toHaveLength(4);
    expect(plan.stops.map((s) => s.hunkIndex)).toEqual([0, 1, undefined, undefined]);
    expect(plan.stops.map((s) => s.visualIndex)).toEqual([undefined, undefined, 0, 1]);
  });
});

describe('linkStops: which mark on the original pages shows which change of the list', () => {
  const stop = (id: number, label: string, hunkIndex?: number): OriginalStop => ({
    id,
    pairIndex: 0,
    kind: hunkIndex === undefined ? 'visual' : 'text',
    yPt: 0,
    label,
    hunkIndex,
  });

  it('links by label and order, and gives every mark of one change to that change', () => {
    const { toOriginal, toFlowing } = linkStops(
      [
        { stop: 1, label: 'p. 1' },
        { stop: 2, label: 'p. 1' },
        { stop: 3, label: 'p. 2' },
      ],
      [stop(1, 'p. 1', 4), stop(2, 'p. 1', 4), stop(3, 'p. 1', 7), stop(4, 'p. 2', 9), stop(5, 'p. 2')],
    );
    expect([...toOriginal]).toEqual([
      [1, 1],
      [2, 3],
      [3, 4],
    ]);
    expect([...toFlowing]).toEqual([
      [1, 1],
      [2, 1],
      [3, 2],
      [4, 3],
    ]);
  });

  it('claims nothing where the two sides count a different number of changes', () => {
    const { toOriginal, toFlowing } = linkStops(
      [
        { stop: 1, label: 'p. 1' },
        { stop: 2, label: 'p. 2' },
      ],
      [stop(1, 'p. 1', 0), stop(2, 'p. 1', 1), stop(3, 'p. 2', 2)],
    );
    expect([...toOriginal]).toEqual([[2, 3]]);
    expect([...toFlowing]).toEqual([[3, 2]]);
  });
});
