import { PDFDocument, StandardFonts } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import { checkChangedPages } from '../../src/checker';
import { readPdf } from '../../src/checker/pdf';
import { checkAnnotatedOriginalPdf } from '../../src/checker/pdf-compare-check';
import { unzip } from '../../src/common/zip';
import { makeChangedPagesPdf } from '../../src/producer/changed-pages';
import {
  PDF_COMPARE_VERIFICATION_LINE,
  buildAnnotatedOriginalPdf,
  buildFlowingRedlinePdf,
  buildStaticRedlineDocx,
  sanitizeWinAnsi,
  type PdfExportMeta,
} from '../../src/producer/local-exporters';
import type { PdfCompareOutput, VisualDiffBox } from '../../src/producer/pdf-protocol';

function sampleDiff(): PdfCompareOutput {
  return {
    orig_tokens: 18,
    mod_tokens: 19,
    body_hunks: [],
    footnote_hunks: [],
    counts: { insertions: 2, deletions: 1, moves: 1 },
    page_map: [
      { orig_page: 1, mod_page: 1, kind: 'matched' },
      { orig_page: 2, mod_page: 2, kind: 'matched' },
    ],
    body_blocks: [
      {
        id: 1,
        kind: 'Heading',
        level: 1,
        stream: 'body',
        hunks: [
          {
            op: 'equal',
            stream: 'body',
            move_id: null,
            text: '1. DEFINITIONS',
            normalized: '1 definitions',
            token_count: 2,
            orig_boxes: [{ page: 1, x: 72, y: 72, w: 120, h: 14 }],
            mod_boxes: [{ page: 1, x: 72, y: 72, w: 120, h: 14 }],
          },
        ],
      },
      {
        id: 2,
        kind: 'Paragraph',
        level: null,
        stream: 'body',
        hunks: [
          {
            op: 'equal',
            stream: 'body',
            move_id: null,
            text: 'Payment is due within',
            normalized: 'payment is due within',
            token_count: 4,
            orig_boxes: [{ page: 1, x: 72, y: 120, w: 160, h: 12 }],
            mod_boxes: [{ page: 1, x: 72, y: 120, w: 160, h: 12 }],
          },
          {
            op: 'delete',
            stream: 'body',
            move_id: null,
            text: 'thirty',
            normalized: 'thirty',
            token_count: 1,
            orig_boxes: [{ page: 1, x: 240, y: 120, w: 40, h: 12 }],
            mod_boxes: [],
          },
          {
            op: 'insert',
            stream: 'body',
            move_id: null,
            text: 'forty five',
            normalized: 'forty five',
            token_count: 2,
            orig_boxes: [],
            mod_boxes: [{ page: 1, x: 240, y: 120, w: 60, h: 12 }],
          },
          {
            op: 'equal',
            stream: 'body',
            move_id: null,
            text: 'days of invoice.',
            normalized: 'days of invoice',
            token_count: 3,
            orig_boxes: [{ page: 1, x: 310, y: 120, w: 100, h: 12 }],
            mod_boxes: [{ page: 1, x: 310, y: 120, w: 100, h: 12 }],
          },
        ],
      },
      {
        id: 3,
        kind: 'Paragraph',
        level: null,
        stream: 'body',
        hunks: [
          {
            op: 'move_from',
            stream: 'body',
            move_id: 1,
            text: 'Confidential information remains protected.',
            normalized: 'confidential information remains protected',
            token_count: 4,
            orig_boxes: [{ page: 2, x: 72, y: 200, w: 220, h: 12 }],
            mod_boxes: [],
          },
          {
            op: 'move_to',
            stream: 'body',
            move_id: 1,
            text: 'Confidential information remains protected.',
            normalized: 'confidential information remains protected',
            token_count: 4,
            orig_boxes: [],
            mod_boxes: [{ page: 2, x: 72, y: 300, w: 220, h: 12 }],
          },
        ],
      },
    ],
    footnote_blocks: [
      {
        id: 4,
        kind: 'Paragraph',
        level: null,
        stream: 'footnote',
        hunks: [
          {
            op: 'equal',
            stream: 'footnote',
            move_id: null,
            text: '1 Excluding Taxes.',
            normalized: '1 excluding taxes',
            token_count: 3,
            orig_boxes: [{ page: 1, x: 72, y: 710, w: 100, h: 9 }],
            mod_boxes: [{ page: 1, x: 72, y: 710, w: 100, h: 9 }],
          },
        ],
      },
    ],
  };
}

const META: PdfExportMeta = {
  originalName: 'original-contract.pdf',
  modifiedName: 'modified-contract.pdf',
  comparedAt: '14 December 2026 at 19:30 (UTC+00:00)',
  visualChangeCount: 1,
};

describe('Phase 1 local browser exporters (PR C Task 6)', () => {
  it('static_docx_builds_cover_body_footnotes_and_litera_styles', async () => {
    const docx = await buildStaticRedlineDocx(sampleDiff(), META);
    const parts = await unzip(docx);

    expect(parts.has('[Content_Types].xml')).toBe(true);
    expect(parts.has('_rels/.rels')).toBe(true);
    expect(parts.has('word/document.xml')).toBe(true);
    expect(parts.has('word/styles.xml')).toBe(true);
    expect(parts.has('word/footnotes.xml')).toBe(true);
    expect(parts.has('word/_rels/document.xml.rels')).toBe(true);

    const docXml = new TextDecoder().decode(parts.get('word/document.xml')!);
    const footnotesXml = new TextDecoder().decode(parts.get('word/footnotes.xml')!);

    expect(docXml).toContain('original-contract.pdf');
    expect(docXml).toContain('modified-contract.pdf');
    expect(docXml).toContain(PDF_COMPARE_VERIFICATION_LINE.replace('&', '&amp;'));
    expect(docXml).not.toContain('Mathematically Verified');
    expect(docXml).toContain('Insertions: 2');
    expect(docXml).toContain('Deletions: 1');
    expect(docXml).toContain('Moves: 1');

    // Litera static styles present and zero tracked-change tags left behind
    expect(docXml).toContain('w:val="0000FF"');
    expect(docXml).toContain('<w:u w:val="double"/>');
    expect(docXml).toContain('w:val="FF0000"');
    expect(docXml).toContain('<w:strike/>');
    expect(docXml).toContain('w:val="008000"');
    expect(docXml).toContain('<w:dstrike/>');
    expect(docXml).not.toMatch(/<w:(ins|del|moveFrom|moveTo)\b/);
    expect(footnotesXml).toContain('Excluding Taxes.');
    expect(footnotesXml).not.toMatch(/<w:(ins|del|moveFrom|moveTo)\b/);
  });

  it('flowing_pdf_draws_cover_and_colored_strokes_for_changed_pages_cutter', async () => {
    const diff = sampleDiff();
    const staticDocx = await buildStaticRedlineDocx(diff, META);
    const flowingPdf = await buildFlowingRedlinePdf(diff, META);

    expect(String.fromCharCode(...flowingPdf.subarray(0, 5))).toBe('%PDF-');
    const reading = await readPdf(flowingPdf);
    expect(reading.pages).toBeGreaterThanOrEqual(2);

    const page1Text = reading.chars
      .filter((c) => c.page === 1)
      .map((c) => c.c)
      .join('');
    expect(page1Text).toContain(PDF_COMPARE_VERIFICATION_LINE.replace(/\s+/g, ''));
    expect(page1Text).toContain('Insertions:2');
    expect(page1Text).toContain('Deletions:1');
    expect(page1Text).toContain('Moves:1');

    // Verify existing Changed Pages cutter and Checker accept the local Flowing Redline PDF seamlessly
    const cut = await makeChangedPagesPdf(flowingPdf, staticDocx);
    expect(cut.kept).toEqual([1, 2]);
    const report = await checkChangedPages({
      staticRedline: staticDocx,
      pdf: flowingPdf,
      changedPages: cut.pdf,
    });
    expect(report.passed).toBe(true);
  });

  it('annotated_original_pdf_prepends_cover_and_bounds_highlights_even_when_visual_only', async () => {
    const targetDoc = await PDFDocument.create();
    const font = await targetDoc.embedFont(StandardFonts.Helvetica);
    const p1 = targetDoc.addPage([612, 792]);
    p1.drawText('Master Services Agreement', { x: 72, y: 700, size: 12, font });
    const p2 = targetDoc.addPage([612, 792]);
    p2.drawText('Signature Block', { x: 72, y: 650, size: 12, font });
    const targetBytes = await targetDoc.save();

    const visualOnlyDiff: PdfCompareOutput = {
      orig_tokens: 8,
      mod_tokens: 8,
      body_hunks: [],
      footnote_hunks: [],
      counts: { insertions: 0, deletions: 0, moves: 0 },
      page_map: [
        { orig_page: 1, mod_page: 1, kind: 'matched' },
        { orig_page: 2, mod_page: 2, kind: 'matched' },
      ],
      body_blocks: [
        {
          id: 1,
          kind: 'Paragraph',
          level: null,
          stream: 'body',
          hunks: [
            {
              op: 'equal',
              stream: 'body',
              move_id: null,
              text: 'Master Services Agreement Signature Block',
              normalized: 'master services agreement signature block',
              token_count: 5,
              orig_boxes: [{ page: 1, x: 72, y: 80, w: 200, h: 12 }],
              mod_boxes: [{ page: 1, x: 72, y: 80, w: 200, h: 12 }],
            },
          ],
        },
      ],
      footnote_blocks: [],
    };
    const visualBoxes: VisualDiffBox[] = [
      {
        orig_page: 2,
        mod_page: 2,
        bbox: { x: 40, y: 50, w: 120, h: 40 },
        changed_pixel_count: 450,
      },
      // Out-of-bounds visual box must be clamped cleanly inside target MediaBox
      {
        orig_page: 2,
        mod_page: 2,
        bbox: { x: -30, y: 760, w: 900, h: 150 },
        changed_pixel_count: 120,
      },
    ];

    const annotated = await buildAnnotatedOriginalPdf(targetBytes, visualOnlyDiff, visualBoxes, META);
    const reading = await readPdf(annotated);
    expect(reading.pages).toBe(3);

    for (const shape of reading.shapes.filter((s) => s.page >= 2)) {
      const [pageW, pageH] = reading.sizes[shape.page - 1]!;
      expect(shape.x1).toBeGreaterThanOrEqual(-0.5);
      expect(shape.y1).toBeGreaterThanOrEqual(-0.5);
      expect(shape.x2).toBeLessThanOrEqual(pageW + 0.5);
      expect(shape.y2).toBeLessThanOrEqual(pageH + 0.5);
    }

    // Also stamp text boxes with out-of-bounds coords onto target PDF
    const textAnnotated = await buildAnnotatedOriginalPdf(targetBytes, sampleDiff(), [], META);
    const textReading = await readPdf(textAnnotated);
    expect(textReading.pages).toBe(3);
    expect(textReading.shapes.some((s) => s.page === 2)).toBe(true);
  });

  it('handles_non_winansi_characters_without_crashing', async () => {
    const tricky = '§1.1 — “Confidential™” means ‘protected’ → €100 … 😊 合同';
    const clean = sanitizeWinAnsi(tricky);
    expect(clean.length).toBeGreaterThan(0);

    const diff = sampleDiff();
    diff.body_blocks[1]!.hunks[0]!.text = tricky;

    const pdf = await buildFlowingRedlinePdf(diff, {
      ...META,
      originalName: '“orig”—™.pdf',
    });
    expect(String.fromCharCode(...pdf.subarray(0, 5))).toBe('%PDF-');
  });

  it('preserves_typography_inline_styles_tables_and_passes_annotated_checker', async () => {
    const richDiff: PdfCompareOutput = {
      ...sampleDiff(),
      typography: {
        page_width_pt: 612,
        page_height_pt: 792,
        margin_left_pt: 72,
        margin_right_pt: 72,
        margin_top_pt: 72,
        margin_bottom_pt: 72,
        body_font_family: 'Arial',
        body_font_size_pt: 12,
        body_line_height_pt: 15,
      },
      body_blocks: [
        {
          id: 1,
          kind: 'Heading',
          level: 1,
          stream: 'body',
          align: 'center',
          font_size_pt: 14,
          hunks: [
            {
              op: 'equal',
              stream: 'body',
              move_id: null,
              text: 'AGREEMENT',
              normalized: 'agreement',
              token_count: 1,
              orig_boxes: [{ page: 1, x: 250, y: 72, w: 110, h: 14 }],
              mod_boxes: [{ page: 1, x: 250, y: 72, w: 110, h: 14 }],
              runs: [{ text: 'AGREEMENT', bold: true, italic: false, font_size: 14, font_family: 'Arial' }],
            },
          ],
        },
        {
          id: 2,
          kind: 'Paragraph',
          level: null,
          stream: 'body',
          indent_left_pt: 36,
          first_line_indent_pt: -18,
          space_after_pt: 10,
          line_height_pt: 14,
          font_size_pt: 12,
          hunks: [
            {
              op: 'equal',
              stream: 'body',
              move_id: null,
              text: '"End User" means Customer.',
              normalized: 'end user means customer',
              token_count: 5,
              orig_boxes: [{ page: 1, x: 72, y: 120, w: 180, h: 12 }],
              mod_boxes: [{ page: 1, x: 72, y: 120, w: 180, h: 12 }],
              runs: [
                { text: '"End User"', bold: true, italic: false, font_size: 12, font_family: 'Arial' },
                { text: ' means ', bold: false, italic: false, font_size: 12, font_family: 'Arial' },
                { text: 'Customer.', bold: false, italic: true, font_size: 12, font_family: 'Arial' },
              ],
            },
            {
              op: 'delete',
              stream: 'body',
              move_id: null,
              text: 'old term',
              normalized: 'old term',
              token_count: 2,
              orig_boxes: [{ page: 1, x: 260, y: 120, w: 50, h: 12 }],
              mod_boxes: [],
            },
            {
              op: 'insert',
              stream: 'body',
              move_id: null,
              text: 'new term',
              normalized: 'new term',
              token_count: 2,
              orig_boxes: [],
              mod_boxes: [{ page: 1, x: 260, y: 120, w: 50, h: 12 }],
            },
          ],
        },
        {
          id: 3,
          kind: 'TableRow',
          level: null,
          stream: 'body',
          hunks: [],
          cells: [
            [
              {
                op: 'equal',
                stream: 'body',
                move_id: null,
                text: 'By:',
                normalized: 'by',
                token_count: 1,
                orig_boxes: [{ page: 1, x: 72, y: 200, w: 20, h: 12 }],
                mod_boxes: [{ page: 1, x: 72, y: 200, w: 20, h: 12 }],
              },
            ],
            [
              {
                op: 'equal',
                stream: 'body',
                move_id: null,
                text: 'Authorized Signatory',
                normalized: 'authorized signatory',
                token_count: 2,
                orig_boxes: [{ page: 1, x: 220, y: 200, w: 120, h: 12 }],
                mod_boxes: [{ page: 1, x: 220, y: 200, w: 120, h: 12 }],
              },
            ],
          ],
        },
      ],
    };

    const docxBytes = await buildStaticRedlineDocx(richDiff, META);
    const pkg = await unzip(docxBytes);
    const stylesXml = new TextDecoder().decode(pkg.get('word/styles.xml')!);
    const docXml = new TextDecoder().decode(pkg.get('word/document.xml')!);
    expect(stylesXml).toContain('w:ascii="Arial"');
    expect(stylesXml).toContain('<w:sz w:val="24"/>');
    expect(docXml).toContain('<w:jc w:val="center"/>');
    expect(docXml).toContain('w:left="720" w:hanging="360"');
    expect(docXml).toContain('<w:tbl>');
    expect(docXml).toContain('<w:i/>');

    const flowPdf = await buildFlowingRedlinePdf(richDiff, META);
    const flowDoc = await PDFDocument.load(flowPdf);
    expect(flowDoc.getPageCount()).toBeGreaterThanOrEqual(2);
    expect(String.fromCharCode(...flowPdf.subarray(0, 5))).toBe('%PDF-');

    const baseTarget = await PDFDocument.create();
    const p1 = baseTarget.addPage([612, 792]);
    const font = await baseTarget.embedFont(StandardFonts.Helvetica);
    p1.drawText('Sample target page', { x: 72, y: 700, size: 12, font });
    const targetBytes = await baseTarget.save();
    const annotated = await buildAnnotatedOriginalPdf(targetBytes, richDiff, [], {
      ...META,
      targetSide: 'modified',
    });
    const report = await checkAnnotatedOriginalPdf({ targetPdf: targetBytes, annotatedPdf: annotated });
    expect(report.passed).toBe(true);
  });
});
