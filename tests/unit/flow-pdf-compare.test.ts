import { describe, expect, it, vi } from 'vitest';
import { CHECK_TITLES, CHECKS_FOR, type CheckId, type CheckReport, type VisualPairAudit } from '../../src/checker';
import {
  runAnnotatedOriginalPdf,
  runPdfComparison,
  type AnnotatedFlowDependencies,
  type PdfFlowDependencies,
  type PdfFlowInput,
} from '../../src/app/flow';
import type { CanonicalDoc, PdfAnalysis, PdfCompareOutput, VisualDiffBox } from '../../src/producer/pdf-protocol';

const pdfBytes = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37]);
const docxBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04]);

function dummyDoc(sourceKind: 'Pdf' | 'Docx', pages = 2): CanonicalDoc {
  return {
    source_kind: sourceKind,
    page_count: pages,
    body_blocks: [],
    footnote_blocks: [],
    stripped_margins: 0,
    raw_tokens: 10,
  };
}

function dummyAnalysis(pagesNeedingOcr: number[] = []): PdfAnalysis {
  return {
    doc: dummyDoc('Pdf', 2),
    pages_needing_ocr: pagesNeedingOcr.map((page) => ({ page, reasons: ['scanned'] })),
    visual_fingerprints: [
      { page: 1, digest: 'aaa', has_raster_or_vector: false },
      { page: 2, digest: 'bbb', has_raster_or_vector: pagesNeedingOcr.includes(2) },
    ],
    has_tr3_pages: false,
    table_pages: [],
    multi_column_pages: [],
  };
}

function dummyDiff(): PdfCompareOutput {
  return {
    orig_tokens: 10,
    mod_tokens: 11,
    body_hunks: [],
    footnote_hunks: [],
    counts: { insertions: 1, deletions: 0, moves: 0 },
    page_map: [
      { orig_page: 1, mod_page: 1, kind: 'matched' },
      { orig_page: 2, mod_page: 2, kind: 'matched' },
    ],
    body_blocks: [],
    footnote_blocks: [],
  };
}

function makeReport(
  kind: 'pdf-compare' | 'annotated-original-pdf',
  failing: CheckId[] = [],
  claimPassed = failing.length === 0,
  omit?: CheckId,
): CheckReport {
  return {
    output: kind,
    passed: claimPassed,
    checks: CHECKS_FOR[kind]
      .filter((id) => id !== omit)
      .map((id) => ({
        id,
        title: CHECK_TITLES[id],
        passed: !failing.includes(id),
        failure: failing.includes(id) ? { message: `${id} failed` } : undefined,
      })),
  };
}

function baseInput(): PdfFlowInput {
  return {
    original: pdfBytes,
    modified: pdfBytes,
    originalKind: 'pdf',
    modifiedKind: 'pdf',
    details: {
      originalName: 'orig.pdf',
      modifiedName: 'mod.pdf',
      comparedAt: '14 December 2026 at 20:15 (UTC+00:00)',
    },
  };
}

function baseDeps(overrides: Partial<PdfFlowDependencies> = {}): PdfFlowDependencies {
  return {
    analyzePdf: vi.fn(async () => dummyAnalysis([])),
    extractDocxIr: vi.fn(async () => dummyDoc('Docx', 1)),
    compareIr: vi.fn(async () => dummyDiff()),
    rasterizePages: vi.fn(async function* (_pdf, pages) {
      for (const p of pages) {
        yield { page: p, width: 100, height: 100, pdfWidthPt: 612, pdfHeightPt: 792, rgba: new Uint8ClampedArray(4) };
      }
    }),
    ocrPages: vi.fn(async (frames) => {
      const pages = [];
      for await (const f of frames) {
        pages.push({ page: f.page, width_pt: f.pdfWidthPt, height_pt: f.pdfHeightPt, lines: [] });
      }
      return { pages };
    }),
    runVisualDiff: vi.fn(async () => ({
      boxes: [{ orig_page: 2, mod_page: 2, bbox: { x: 10, y: 10, w: 30, h: 20 }, changed_pixel_count: 150 }],
      auditedPairs: [{ origPage: 2, modPage: 2, kind: 'matched' }] satisfies VisualPairAudit[],
    })),
    buildStaticDocx: vi.fn(async () => docxBytes),
    buildFlowingPdf: vi.fn(async () => pdfBytes),
    checkPdfCompare: vi.fn(async () => makeReport('pdf-compare')),
    ...overrides,
  };
}

describe('Phase 1 flow orchestration & release gating (PR C Task 8)', () => {
  it('releases_outputs_only_when_all_pdf_compare_checks_pass', async () => {
    const deps = baseDeps();
    const res = await runPdfComparison(baseInput(), deps);

    expect(res.report.passed).toBe(true);
    expect(res.released).toBeDefined();
    expect(res.released!.staticDocx).toEqual(docxBytes);
    expect(res.released!.flowingPdf).toEqual(pdfBytes);
    expect(res.released!.visualBoxes).toHaveLength(1);
    expect(res.released!.visualAudit).toEqual([{ origPage: 2, modPage: 2, kind: 'matched' }]);
    // Digital pages needed no OCR so rasterizePages/ocrPages were never called
    expect(deps.rasterizePages).not.toHaveBeenCalled();
    expect(deps.ocrPages).not.toHaveBeenCalled();
  });

  it.each(CHECKS_FOR['pdf-compare'])(
    'withholds_all_outputs_when_%s_fails_even_if_report_claims_passed',
    async (failingId) => {
      const deps = baseDeps({
        checkPdfCompare: vi.fn(async () => makeReport('pdf-compare', [failingId], true)),
      });
      const res = await runPdfComparison(baseInput(), deps);
      expect(res.report.passed).toBe(false);
      expect(res.released).toBeUndefined();
    },
  );

  it('withholds_all_outputs_when_checker_omits_a_check_or_crashes', async () => {
    const omitted = baseDeps({
      checkPdfCompare: vi.fn(async () => makeReport('pdf-compare', [], true, 'pdf-cmp-ocr-coverage')),
    });
    const resOmitted = await runPdfComparison(baseInput(), omitted);
    expect(resOmitted.report.passed).toBe(false);
    expect(resOmitted.released).toBeUndefined();

    const crashed = baseDeps({
      checkPdfCompare: vi.fn(async () => {
        throw new Error('checker worker died');
      }),
    });
    const resCrashed = await runPdfComparison(baseInput(), crashed);
    expect(resCrashed.report.passed).toBe(false);
    expect(resCrashed.released).toBeUndefined();
  });

  it('records_tokenCount_0_for_blank_or_cursive_scanned_pages_and_aborts_cleanly_on_AbortSignal', async () => {
    let capturedAudit: unknown;
    const onOcrNeeded = vi.fn();
    const deps = baseDeps({
      analyzePdf: vi.fn(async (_bytes) => dummyAnalysis([2])),
      onOcrNeeded,
      checkPdfCompare: vi.fn(async (input) => {
        capturedAudit = input.ocrAudit;
        return makeReport('pdf-compare');
      }),
    });

    const greenRes = await runPdfComparison(baseInput(), deps);
    expect(onOcrNeeded).toHaveBeenCalledWith({ origPages: [2], modPages: [2], totalPages: 2 });
    expect(greenRes.released).toBeDefined();
    expect(capturedAudit).toEqual({
      original: [{ page: 2, tokenCount: 0 }],
      modified: [{ page: 2, tokenCount: 0 }],
    });

    // Mid-OCR cancellation via AbortSignal throws AbortError and skips compareIr / Checker
    const controller = new AbortController();
    const abortDeps = baseDeps({
      analyzePdf: vi.fn(async () => dummyAnalysis([2])),
      ocrPages: vi.fn(async () => {
        controller.abort();
        throw new DOMException('OCR cancelled', 'AbortError');
      }),
      signal: controller.signal,
    });

    await expect(runPdfComparison(baseInput(), abortDeps)).rejects.toMatchObject({ name: 'AbortError' });
    expect(abortDeps.compareIr).not.toHaveBeenCalled();
    expect(abortDeps.checkPdfCompare).not.toHaveBeenCalled();
  });

  it('runAnnotatedOriginalPdf_builds_lazily_and_withholds_when_pdf_cmp_boxes_fails', async () => {
    const visualBoxes: VisualDiffBox[] = [
      { orig_page: 2, mod_page: 2, bbox: { x: 20, y: 20, w: 60, h: 30 }, changed_pixel_count: 200 },
    ];
    const okDeps: AnnotatedFlowDependencies = {
      buildAnnotated: vi.fn(async () => pdfBytes),
      checkAnnotated: vi.fn(async () => makeReport('annotated-original-pdf')),
    };

    const ok = await runAnnotatedOriginalPdf(
      pdfBytes,
      dummyDiff(),
      visualBoxes,
      baseInput().details,
      okDeps,
    );
    expect(ok.report.passed).toBe(true);
    expect(ok.file).toEqual(pdfBytes);

    const failDeps: AnnotatedFlowDependencies = {
      buildAnnotated: vi.fn(async () => pdfBytes),
      checkAnnotated: vi.fn(async () => makeReport('annotated-original-pdf', ['pdf-cmp-boxes'], true)),
    };
    const withheld = await runAnnotatedOriginalPdf(
      pdfBytes,
      dummyDiff(),
      visualBoxes,
      baseInput().details,
      failDeps,
    );
    expect(withheld.report.passed).toBe(false);
    expect(withheld.file).toBeUndefined();

    const crashDeps: AnnotatedFlowDependencies = {
      buildAnnotated: vi.fn(async () => pdfBytes),
      checkAnnotated: vi.fn(async () => {
        throw new Error('boxes checker failed');
      }),
    };
    const crashed = await runAnnotatedOriginalPdf(
      pdfBytes,
      dummyDiff(),
      visualBoxes,
      baseInput().details,
      crashDeps,
    );
    expect(crashed.report.passed).toBe(false);
    expect(crashed.file).toBeUndefined();
  });

  it('does_not_fabricate_tokenCount_0_when_ocrPages_silently_drops_a_page_and_forwards_targetSide', async () => {
    let capturedAudit: unknown;
    const droppedOcrDeps = baseDeps({
      analyzePdf: vi.fn(async () => dummyAnalysis([2])),
      ocrPages: vi.fn(async () => ({ pages: [] })),
      checkPdfCompare: vi.fn(async (input) => {
        capturedAudit = input.ocrAudit;
        // Real Checker fails pdf-cmp-ocr-coverage when page 2 is absent from ocrAudit
        return makeReport('pdf-compare', ['pdf-cmp-ocr-coverage']);
      }),
    });

    const omittedRes = await runPdfComparison(baseInput(), droppedOcrDeps);
    expect(omittedRes.report.passed).toBe(false);
    expect(omittedRes.released).toBeUndefined();
    expect(capturedAudit).toEqual({
      original: [],
      modified: [],
    });

    const reverseWordRes = await runPdfComparison(
      { ...baseInput(), originalKind: 'pdf', modifiedKind: 'docx' },
      baseDeps(),
    );
    expect(reverseWordRes.report.passed).toBe(true);
    expect(reverseWordRes.released?.targetSide).toBe('original');

    const forwarded: { targetSide?: string; visualChangeCount?: number; expectedVisualCount?: number } = {};
    const annotatedDeps: AnnotatedFlowDependencies = {
      buildAnnotated: vi.fn(async (_target, _diff, _boxes, meta) => {
        forwarded.targetSide = meta.targetSide;
        forwarded.visualChangeCount = meta.visualChangeCount;
        return pdfBytes;
      }),
      checkAnnotated: vi.fn(async (input) => {
        forwarded.expectedVisualCount = input.expectedVisualCount;
        return makeReport('annotated-original-pdf');
      }),
    };

    const annotatedRes = await runAnnotatedOriginalPdf(
      pdfBytes,
      dummyDiff(),
      [],
      baseInput().details,
      annotatedDeps,
      { targetSide: 'original', visualChangeCount: undefined },
    );
    expect(annotatedRes.report.passed).toBe(true);
    expect(forwarded).toEqual({
      targetSide: 'original',
      visualChangeCount: undefined,
      expectedVisualCount: 0,
    });
  });
});
