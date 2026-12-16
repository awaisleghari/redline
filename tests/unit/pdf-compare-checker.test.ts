import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  Document,
  ExternalHyperlink,
  FootnoteReferenceRun,
  HeadingLevel,
  Packer,
  Paragraph,
  TextRun,
} from 'docx';
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import {
  PDF_COMPARE_CHECKS,
  PDF_COMPARE_TIER,
  checkAnnotatedOriginalPdf,
  checkPdfCompare,
  reportAsText,
  type OcrAudit,
  type VisualPairAudit,
} from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { docxToCanonicalIr } from '../../src/producer/docx-to-ir';
import {
  PDF_COMPARE_VERIFICATION_LINE,
  buildAnnotatedOriginalPdf,
  buildFlowingRedlinePdf,
  buildStaticRedlineDocx,
  type PdfExportMeta,
} from '../../src/producer/local-exporters';
import initWasm, { analyze_pdf, compare_docs } from '../../src/producer/pdf-wasm/pdf_compare_wasm.js';
import type { PdfAnalysis, PdfCompareOutput, VisualDiffBox } from '../../src/producer/pdf-protocol';

beforeAll(async () => {
  const wasmBytes = readFileSync(join(process.cwd(), 'src', 'producer', 'pdf-wasm', 'pdf_compare_wasm_bg.wasm'));
  await initWasm({ module_or_path: wasmBytes });
});

async function makeDigitalContractPdf(pages: { heading: string; body: string }[], addStampOnPage2 = false): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  const regular = await doc.embedFont(StandardFonts.Helvetica);

  pages.forEach((p, idx) => {
    const page = doc.addPage([612, 792]);
    page.drawText(p.heading, { x: 72, y: 710, size: 13, font: bold });
    page.drawText(p.body, { x: 72, y: 675, size: 11, font: regular, maxWidth: 468, lineHeight: 16 });
    if (addStampOnPage2 && idx === 1) {
      // Non-text vector graphics stamp (> 3 pt in both dimensions)
      page.drawRectangle({ x: 380, y: 120, width: 140, height: 60, color: rgb(0.2, 0.4, 0.7), opacity: 0.4 });
    }
  });
  return doc.save();
}

function makeTinyPng(): Uint8Array {
  // Minimal valid 1x1 white PNG
  return Uint8Array.from(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aU9sAAAAASUVORK5CYII=',
      'base64',
    ),
  );
}

async function addScannedSignaturePage(pdfBytes: Uint8Array, addInvisibleTr3 = false): Promise<Uint8Array> {
  const doc = await PDFDocument.load(pdfBytes);
  const png = await doc.embedPng(makeTinyPng());
  const page = doc.addPage([612, 792]);
  page.drawImage(png, { x: 72, y: 180, width: 468, height: 400 });
  if (addInvisibleTr3) {
    const font = await doc.embedFont(StandardFonts.Helvetica);
    page.drawText(' ', { x: 0, y: 0, size: 1, font });
    const operatorText = `BT /F1 12 Tf 3 Tr 72 600 Td (Stale hidden OCR text from previous scanner layer) Tj ET`;
    const rawStream = doc.context.flateStream(operatorText);
    const rawRef = doc.context.register(rawStream);
    page.node.addContentStream(rawRef);
  }
  return doc.save();
}

const META: PdfExportMeta = {
  originalName: 'orig.pdf',
  modifiedName: 'mod.pdf',
  comparedAt: '14 December 2026 at 20:00 (UTC+00:00)',
};

async function buildGreenPdfFixture(addGraphicsDiffOnP2 = false) {
  const origPdf = await makeDigitalContractPdf([
    { heading: '1. DEFINITIONS', body: 'Confidential Information means all non-public business data disclosed under this Agreement.' },
    { heading: '2. TERM', body: 'This Agreement shall remain in effect for thirty days from the Effective Date.' },
  ]);
  const modPdf = await makeDigitalContractPdf(
    [
      { heading: '1. DEFINITIONS', body: 'Confidential Information means all proprietary business data disclosed under this Agreement.' },
      { heading: '2. TERM', body: 'This Agreement shall remain in effect for forty five days from the Effective Date.' },
    ],
    addGraphicsDiffOnP2,
  );

  const origAnalysis = JSON.parse(analyze_pdf(origPdf)) as PdfAnalysis;
  const modAnalysis = JSON.parse(analyze_pdf(modPdf)) as PdfAnalysis;
  const diff = JSON.parse(compare_docs(JSON.stringify(origAnalysis.doc), JSON.stringify(modAnalysis.doc))) as PdfCompareOutput;
  const staticDocx = await buildStaticRedlineDocx(diff, META);
  const flowingPdf = await buildFlowingRedlinePdf(diff, META);
  const ocrAudit: OcrAudit = { original: [], modified: [] };
  const visualAudit: VisualPairAudit[] = addGraphicsDiffOnP2
    ? [{ origPage: 2, modPage: 2, kind: 'matched' }]
    : [];

  return { origPdf, modPdf, diff, staticDocx, flowingPdf, ocrAudit, visualAudit };
}

describe('Independent Phase 1 Checker & Sabotage Suite (PR C Task 7)', () => {
  it('passes green PDF-to-PDF baseline and uses the honest Phase 1 verification tier', async () => {
    const f = await buildGreenPdfFixture(false);
    const report = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });

    expect(report.output).toBe('pdf-compare');
    expect(report.checks.map((c) => c.id)).toEqual([...PDF_COMPARE_CHECKS]);
    expect(report.passed).toBe(true);

    const txt = reportAsText(report, {
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      when: new Date('2026-12-14T20:00:00Z'),
    });
    expect(txt).toContain(PDF_COMPARE_TIER);
    expect(txt).not.toContain('Mathematically Verified');
  });

  it('passes green reversed Word-vs-PDF baseline (original.pdf vs modified.docx)', async () => {
    const origPdf = await makeDigitalContractPdf([
      { heading: '1. SCOPE', body: 'Vendor shall deliver initial quarterly compliance notices promptly.' },
    ]);
    const wordDoc = new Document({
      sections: [
        {
          children: [
            new Paragraph({ text: '1. SCOPE', heading: HeadingLevel.HEADING_1 }),
            new Paragraph({ text: 'Vendor shall deliver complete quarterly compliance notices promptly.' }),
          ],
        },
      ],
    });
    const modDocx = new Uint8Array(await Packer.toBuffer(wordDoc));

    const origAnalysis = JSON.parse(analyze_pdf(origPdf)) as PdfAnalysis;
    const modDocIr = await docxToCanonicalIr(modDocx);
    const diff = JSON.parse(compare_docs(JSON.stringify(origAnalysis.doc), JSON.stringify(modDocIr))) as PdfCompareOutput;

    const wordMeta: PdfExportMeta = {
      originalName: 'orig.pdf',
      modifiedName: 'mod.docx',
      comparedAt: META.comparedAt,
      targetSide: 'original',
    };
    const staticDocx = await buildStaticRedlineDocx(diff, wordMeta);
    const flowingPdf = await buildFlowingRedlinePdf(diff, wordMeta);

    const report = await checkPdfCompare({
      original: origPdf,
      modified: modDocx,
      originalKind: 'pdf',
      modifiedKind: 'docx',
      originalName: wordMeta.originalName,
      modifiedName: wordMeta.modifiedName,
      comparedAt: wordMeta.comparedAt,
      flowingPdf,
      staticDocx,
      ocrAudit: { original: [], modified: [] },
      visualAudit: [],
    });

    expect(report.passed).toBe(true);
  });

  it('Sabotage 1: catches dropped paragraph/page in Flowing Redline PDF (orig/mod coverage)', async () => {
    const f = await buildGreenPdfFixture(false);
    // Drop block 2 completely from the Flowing PDF only (Static DOCX remains intact!)
    const truncatedDiff: PdfCompareOutput = {
      ...f.diff,
      body_blocks: f.diff.body_blocks.slice(0, 1),
    };
    const truncatedFlowingPdf = await buildFlowingRedlinePdf(truncatedDiff, META);

    const report = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: truncatedFlowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });

    expect(report.passed).toBe(false);
    const failedIds = report.checks.filter((c) => !c.passed).map((c) => c.id);
    expect(failedIds).toContain('pdf-cmp-orig-coverage');
    expect(failedIds).toContain('pdf-cmp-mod-coverage');
  });

  it('Sabotage 2 & 4: fails when 0-word scanned page is omitted from ocrAudit, and PASSES when recorded as tokenCount: 0', async () => {
    const f = await buildGreenPdfFixture(false);
    const modWithScan = await addScannedSignaturePage(f.modPdf, false);

    // Sabotage 2: omit page 3 scanned wet-ink signature page from ocrAudit.modified
    const skippedReport = await checkPdfCompare({
      original: f.origPdf,
      modified: modWithScan,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: { original: [], modified: [] },
      visualAudit: [],
    });
    expect(skippedReport.passed).toBe(false);
    expect(skippedReport.checks.find((c) => c.id === 'pdf-cmp-ocr-coverage')?.passed).toBe(false);

    // Sabotage 4 (Green edge case): page 3 scanned wet-ink signature IS recorded with tokenCount: 0 -> passes cleanly
    const recordedReport = await checkPdfCompare({
      original: f.origPdf,
      modified: modWithScan,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: { original: [], modified: [{ page: 3, tokenCount: 0 }] },
      visualAudit: [],
    });
    expect(recordedReport.checks.find((c) => c.id === 'pdf-cmp-ocr-coverage')?.passed).toBe(true);
    expect(recordedReport.passed).toBe(true);
  });

  it('Sabotage 3: fails when a hidden 3 Tr text-layer page is omitted from ocrAudit', async () => {
    const f = await buildGreenPdfFixture(false);
    // Add page 3 carrying >= 30 visible chars PLUS a substantial `3 Tr` hidden text stream (no scan image)
    const doc = await PDFDocument.load(f.modPdf);
    const font = await doc.embedFont(StandardFonts.Helvetica);
    const p3 = doc.addPage([612, 792]);
    p3.drawText('Visible digital header text with well over thirty characters on page three.', {
      x: 72,
      y: 700,
      size: 11,
      font,
    });
    const stream = doc.context.flateStream('BT /F1 12 Tf 3 Tr 72 600 Td (Hidden stale OCR layer with plenty of characters) Tj ET');
    p3.node.addContentStream(doc.context.register(stream));
    const modWithTr3 = await doc.save();

    const report = await checkPdfCompare({
      original: f.origPdf,
      modified: modWithTr3,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: { original: [], modified: [] },
      visualAudit: [],
    });

    expect(report.passed).toBe(false);
    expect(report.checks.find((c) => c.id === 'pdf-cmp-ocr-coverage')?.passed).toBe(false);
  });

  it('Sabotage 5: catches cover-count tampering, leftover <w:ins>, swapped colors, and false tier claims in Static DOCX', async () => {
    const f = await buildGreenPdfFixture(false);

    // 5a: Tamper cover count in Static DOCX
    const partsA = await unzip(f.staticDocx);
    const xmlA = new TextDecoder().decode(partsA.get('word/document.xml')!);
    partsA.set('word/document.xml', new TextEncoder().encode(xmlA.replace(/Insertions: \d+/, 'Insertions: 999')));
    const countTampered = await zip(partsA);
    const repA = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: countTampered,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });
    expect(repA.checks.find((c) => c.id === 'pdf-cmp-consistency')?.passed).toBe(false);

    // 5b: Inject leftover <w:ins> tag
    const partsB = await unzip(f.staticDocx);
    const xmlB = new TextDecoder().decode(partsB.get('word/document.xml')!);
    partsB.set(
      'word/document.xml',
      new TextEncoder().encode(xmlB.replace('</w:body>', '<w:p><w:ins w:id="1" w:author="X"><w:r><w:t>sneaky</w:t></w:r></w:ins></w:p></w:body>')),
    );
    const leftoverDocx = await zip(partsB);
    const repB = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: leftoverDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });
    expect(repB.checks.find((c) => c.id === 'pdf-cmp-consistency')?.passed).toBe(false);

    // 5c: Swap red <-> blue colors in Static DOCX
    const partsC = await unzip(f.staticDocx);
    const xmlC = new TextDecoder().decode(partsC.get('word/document.xml')!);
    partsC.set(
      'word/document.xml',
      new TextEncoder().encode(
        xmlC.replace(/FF0000/g, 'TEMP_RED').replace(/0000FF/g, 'FF0000').replace(/TEMP_RED/g, '0000FF'),
      ),
    );
    const swappedColorDocx = await zip(partsC);
    const repC = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: swappedColorDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });
    expect(repC.checks.find((c) => c.id === 'pdf-cmp-consistency')?.passed).toBe(false);

    // 5d: Claim "Mathematically Verified" in cover
    const partsD = await unzip(f.staticDocx);
    const xmlD = new TextDecoder().decode(partsD.get('word/document.xml')!);
    const replacedXmlD = xmlD.replace(
      PDF_COMPARE_VERIFICATION_LINE.replace('&', '&amp;'),
      'Verification: Mathematically Verified',
    );
    expect(replacedXmlD).not.toBe(xmlD);
    partsD.set('word/document.xml', new TextEncoder().encode(replacedXmlD));
    const falseTierDocx = await zip(partsD);
    const repD = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: falseTierDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });
    expect(repD.checks.find((c) => c.id === 'pdf-cmp-consistency')?.passed).toBe(false);
  });

  it('Sabotage 6: fails pdf-cmp-visual when a graphics-differing page pair is omitted from visualAudit', async () => {
    const f = await buildGreenPdfFixture(true);

    // Pass without (2, 2) in visualAudit -> MUST FAIL
    const missingVisual = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: [],
    });
    expect(missingVisual.passed).toBe(false);
    expect(missingVisual.checks.find((c) => c.id === 'pdf-cmp-visual')?.passed).toBe(false);

    // Include (2, 2) in visualAudit -> PASSES
    const presentVisual = await checkPdfCompare({
      original: f.origPdf,
      modified: f.modPdf,
      originalKind: 'pdf',
      modifiedKind: 'pdf',
      originalName: META.originalName,
      modifiedName: META.modifiedName,
      comparedAt: META.comparedAt,
      flowingPdf: f.flowingPdf,
      staticDocx: f.staticDocx,
      ocrAudit: f.ocrAudit,
      visualAudit: f.visualAudit,
    });
    expect(presentVisual.passed).toBe(true);
  });

  it('Sabotage 7: fails pdf-cmp-boxes when Annotated Original PDF truncates a page or stamps out-of-bounds rectangles', async () => {
    const f = await buildGreenPdfFixture(false);
    const visualBoxes: VisualDiffBox[] = [
      { orig_page: 2, mod_page: 2, bbox: { x: 100, y: 200, w: 80, h: 40 }, changed_pixel_count: 500 },
    ];
    const annotated = await buildAnnotatedOriginalPdf(f.modPdf, f.diff, visualBoxes, META);

    const greenReport = await checkAnnotatedOriginalPdf({
      targetPdf: f.modPdf,
      annotatedPdf: annotated,
      expectedVisualCount: 1,
    });
    expect(greenReport.passed).toBe(true);
    expect(
      reportAsText(greenReport, {
        originalName: META.originalName,
        modifiedName: META.modifiedName,
        when: new Date('2026-12-14T20:00:00Z'),
      }),
    ).toContain(PDF_COMPARE_TIER);

    // 7a: Truncate last page from Annotated Original PDF
    const docTrunc = await PDFDocument.load(annotated);
    docTrunc.removePage(docTrunc.getPageCount() - 1);
    const truncatedBytes = await docTrunc.save();
    const truncReport = await checkAnnotatedOriginalPdf({
      targetPdf: f.modPdf,
      annotatedPdf: truncatedBytes,
      expectedVisualCount: 1,
    });
    expect(truncReport.passed).toBe(false);
    expect(truncReport.checks.find((c) => c.id === 'pdf-cmp-boxes')?.passed).toBe(false);

    // 7b: Stamp an out-of-bounds rectangle beyond 612pt page width
    const docOob = await PDFDocument.load(annotated);
    docOob.getPage(1).drawRectangle({ x: 580, y: 100, width: 120, height: 30, color: rgb(0.3, 0.5, 1), opacity: 0.3 });
    const oobBytes = await docOob.save();
    const oobReport = await checkAnnotatedOriginalPdf({
      targetPdf: f.modPdf,
      annotatedPdf: oobBytes,
      expectedVisualCount: 1,
    });
    expect(oobReport.passed).toBe(false);
    expect(oobReport.checks.find((c) => c.id === 'pdf-cmp-boxes')?.passed).toBe(false);

    // 7c: Expecting visual diffs when annotated PDF stamps zero amber boxes must fail
    const noAmberAnnotated = await buildAnnotatedOriginalPdf(f.modPdf, f.diff, [], META);
    const missingAmberReport = await checkAnnotatedOriginalPdf({
      targetPdf: f.modPdf,
      annotatedPdf: noAmberAnnotated,
      expectedVisualCount: 1,
    });
    expect(missingAmberReport.passed).toBe(false);
    expect(missingAmberReport.checks.find((c) => c.id === 'pdf-cmp-boxes')?.passed).toBe(false);
  });

  it('passes on 2-page repeating header/footer and 10-page standalone Page N of 10 footer', async () => {
    const makeMarginedPdf = async (
      bodies: string[],
      topHeader: string | undefined,
      footerOf: (page: number, total: number) => string,
    ): Promise<Uint8Array> => {
      const doc = await PDFDocument.create();
      const font = await doc.embedFont(StandardFonts.Helvetica);
      for (let i = 0; i < bodies.length; i++) {
        const page = doc.addPage([612, 792]);
        if (topHeader) {
          page.drawText(topHeader, { x: 72, y: 755, size: 9, font });
        }
        page.drawText(bodies[i]!, { x: 72, y: 650, size: 11, font });
        page.drawText(footerOf(i + 1, bodies.length), { x: 72, y: 34, size: 9, font });
      }
      return doc.save();
    };

    const runPair = async (origPdf: Uint8Array, modPdf: Uint8Array) => {
      const origAnalysis = JSON.parse(analyze_pdf(origPdf)) as PdfAnalysis;
      const modAnalysis = JSON.parse(analyze_pdf(modPdf)) as PdfAnalysis;
      const diff = JSON.parse(
        compare_docs(JSON.stringify(origAnalysis.doc), JSON.stringify(modAnalysis.doc)),
      ) as PdfCompareOutput;
      const staticDocx = await buildStaticRedlineDocx(diff, META);
      const flowingPdf = await buildFlowingRedlinePdf(diff, META);
      const visualAudit: VisualPairAudit[] = diff.page_map.map((pm) => ({
        origPage: pm.orig_page ?? undefined,
        modPage: pm.mod_page ?? undefined,
        kind: pm.kind,
      }));
      return checkPdfCompare({
        original: origPdf,
        modified: modPdf,
        originalKind: 'pdf',
        modifiedKind: 'pdf',
        originalName: META.originalName,
        modifiedName: META.modifiedName,
        comparedAt: META.comparedAt,
        flowingPdf,
        staticDocx,
        ocrAudit: { original: [], modified: [] },
        visualAudit,
      });
    };

    // 2-page document with repeating header and differing Page N of 2 footers
    const orig2 = await makeMarginedPdf(
      ['Clause one obligates both parties promptly.', 'Clause two survives termination forever.'],
      'CONFIDENTIAL MASTER AGREEMENT',
      (p, n) => `Page ${p} of ${n}`,
    );
    const mod2 = await makeMarginedPdf(
      ['Clause one obligates both parties promptly.', 'Clause two survives termination indefinitely.'],
      'CONFIDENTIAL MASTER AGREEMENT',
      (p, n) => `Page ${p} of ${n}`,
    );
    const rep2 = await runPair(orig2, mod2);
    expect(rep2.passed).toBe(true);

    // 10-page document exercising multi-digit "Page 10 of 10" standalone footer stripping
    const origBodies10 = Array.from({ length: 10 }, (_, i) => `Section ${i + 1} governs delivery without delay.`);
    const modBodies10 = origBodies10.map((b, i) => (i === 9 ? 'Section 10 governs delivery without holdup.' : b));
    const orig10 = await makeMarginedPdf(origBodies10, undefined, (p, n) => `Page ${p} of ${n}`);
    const mod10 = await makeMarginedPdf(modBodies10, undefined, (p, n) => `Page ${p} of ${n}`);
    const rep10 = await runPair(orig10, mod10);
    expect(rep10.passed).toBe(true);
  });

  it('filters synthetic DOCX markers via CHAR.isText in Word-to-PDF check', async () => {
    const origPdf = await makeDigitalContractPdf([
      { heading: 'Clause', body: 'See vendor portal for revised payment schedule.' },
    ]);
    const wordDoc = new Document({
      footnotes: {
        1: { children: [new Paragraph('Fee applies.')] },
      },
      sections: [
        {
          children: [
            new Paragraph({ text: 'Clause', heading: HeadingLevel.HEADING_1 }),
            new Paragraph({
              children: [
                new TextRun('See '),
                new ExternalHyperlink({
                  link: 'https://portal.example.org/contracts/alpha/bravo/charlie/delta/echo/foxtrot/golf/hotel/india/juliet/kilo',
                  children: [new TextRun({ text: 'vendor portal', style: 'Hyperlink' })],
                }),
                new TextRun(' for updated payment schedule.'),
                new FootnoteReferenceRun(1),
              ],
            }),
          ],
        },
      ],
    });
    const modDocx = new Uint8Array(await Packer.toBuffer(wordDoc));

    const origAnalysis = JSON.parse(analyze_pdf(origPdf)) as PdfAnalysis;
    const modDocIr = await docxToCanonicalIr(modDocx);
    const diff = JSON.parse(
      compare_docs(JSON.stringify(origAnalysis.doc), JSON.stringify(modDocIr)),
    ) as PdfCompareOutput;
    const wordMeta: PdfExportMeta = {
      ...META,
      modifiedName: 'amended.docx',
    };
    const staticDocx = await buildStaticRedlineDocx(diff, wordMeta);
    const flowingPdf = await buildFlowingRedlinePdf(diff, wordMeta);
    const report = await checkPdfCompare({
      original: origPdf,
      modified: modDocx,
      originalKind: 'pdf',
      modifiedKind: 'docx',
      originalName: wordMeta.originalName,
      modifiedName: wordMeta.modifiedName,
      comparedAt: wordMeta.comparedAt,
      flowingPdf,
      staticDocx,
      ocrAudit: { original: [], modified: [] },
      visualAudit: [],
    });

    expect(report.passed).toBe(true);
    expect(report.checks.find((c) => c.id === 'pdf-cmp-mod-coverage')?.passed).toBe(true);
  });
});
