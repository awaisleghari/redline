import { describe, expect, it, vi } from 'vitest';
import {
  MAX_CACHED_CANVASES,
  CanvasLruCache,
  buildOriginalViewPlan,
  defaultVisualDiffEnabled,
  resolvePhase1Banner,
  resolvePhase1ExportAvailability,
} from '../../src/app/pdf-original-view';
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

  it('defaultVisualDiffEnabled_defaults_On_when_pdf_pdf_has_visual_diffs_else_Off', () => {
    expect(defaultVisualDiffEnabled('pdf-pdf', 2)).toBe(true);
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

  it('resolvePhase1Banner_returns_tailored_nudge_messages_or_undefined', () => {
    expect(resolvePhase1Banner({ textChanges: 0, visualCount: 2, ocrPageCount: 1 })).toContain(
      'No text wording changed, but 2 non-text visual differences',
    );
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 1, ocrPageCount: 2 })).toContain(
      'This comparison included scanned pages and 1 non-text visual difference',
    );
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 0, ocrPageCount: 3 })).toContain(
      '3 scanned pages were read with offline OCR',
    );
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 2, ocrPageCount: 0 })).toContain(
      '2 non-text visual changes',
    );
    expect(resolvePhase1Banner({ textChanges: 4, visualCount: 0, ocrPageCount: 0 })).toBeUndefined();
  });

  it('resolvePhase1ExportAvailability_disables_changed_pages_on_0_text_changes_and_keeps_annotated_enabled', () => {
    const visualOnly = resolvePhase1ExportAvailability({
      hasChanges: false,
      visualCount: 1,
      hasStaticDocx: true,
      hasFlowingPdf: true,
    });
    expect(visualOnly['pdf']).toEqual({ enabled: true });
    expect(visualOnly['static']).toEqual({ enabled: true });
    expect(visualOnly['pdf-annotated']).toEqual({ enabled: true });
    expect(visualOnly['pdf-changed'].enabled).toBe(false);
    expect(visualOnly['pdf-changed'].reason).toContain('Use Annotated Original PDF');

    const cb = vi.fn();
    cb();
    expect(cb).toHaveBeenCalledTimes(1);
  });
});
