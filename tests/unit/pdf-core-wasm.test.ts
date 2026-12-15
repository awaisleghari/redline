import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import initWasm, { analyze_pdf, compare_docs } from '../../src/producer/pdf-wasm/pdf_compare_wasm.js';

interface IrBlock {
  id: number;
  kind: 'Heading' | 'Paragraph' | 'TableRow';
  level?: number | null;
  cells?: unknown[][] | null;
  tokens: { raw: string; norm: string; page: number; source: string }[];
  page: number;
}

interface PdfAnalysis {
  doc: {
    source_kind: string;
    page_count: number;
    body_blocks: IrBlock[];
    footnote_blocks: IrBlock[];
    stripped_margins: number;
    raw_tokens: number;
  };
  pages_needing_ocr: { page: number; reasons: string[] }[];
}

interface DiffHunk {
  op: 'equal' | 'insert' | 'delete' | 'move_from' | 'move_to';
  stream: 'body' | 'footnote';
  move_id?: number | null;
  text: string;
  normalized: string;
  token_count: number;
  orig_boxes: { page: number; x: number; y: number; w: number; h: number }[];
  mod_boxes: { page: number; x: number; y: number; w: number; h: number }[];
}

interface PdfCompareOutput {
  orig_tokens: number;
  mod_tokens: number;
  body_hunks: DiffHunk[];
  footnote_hunks: DiffHunk[];
  counts: { insertions: number; deletions: number; moves: number };
  page_map: { orig_page?: number | null; mod_page?: number | null; kind: string }[];
  body_blocks: { id: number; kind: string; stream: string; hunks: DiffHunk[] }[];
  footnote_blocks: { id: number; kind: string; stream: string; hunks: DiffHunk[] }[];
}

beforeAll(async () => {
  const wasmPath = join(process.cwd(), 'public', 'pdf-wasm', 'pdf_compare_wasm_bg.wasm');
  const wasmBytes = readFileSync(wasmPath);
  await initWasm({ module_or_path: wasmBytes });
});

async function buildFootnoteReflowPdf(withInserted12Tokens: boolean): Promise<Uint8Array> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);

  const p1 = pdf.addPage([612, 792]);
  const p2 = pdf.addPage([612, 792]);

  const para1 = 'Section 1. General Covenants. Each party shall perform its obligations diligently.';
  const ins12 = 'The Purchaser shall additionally deliver an executed closing certificate before closing.';
  const para2 = 'Section 2. Delivery. Seller shall deliver the schedules prior to closing.';
  const para3 = 'Section 3. Payment. Buyer shall wire funds to the designated account.';
  const para4 = 'Section 4. Indemnification. Losses shall be subject to the agreed basket.';
  const foot = '1 Drafting Note: Indemnification basket calculations exclude intentional fraud claims.';
  const tail = 'Section 5. Governing Law. This agreement is governed by Delaware law.';

  p1.drawText(para1, { x: 72, y: 710, size: 11, font });
  if (withInserted12Tokens) {
    p1.drawText(ins12, { x: 72, y: 690, size: 11, font });
    p1.drawText(para2, { x: 72, y: 650, size: 11, font });
    p1.drawText(para3, { x: 72, y: 610, size: 11, font });
    p2.drawText(para4, { x: 72, y: 710, size: 11, font });
    p2.drawText(tail, { x: 72, y: 670, size: 11, font });
  } else {
    p1.drawText(para2, { x: 72, y: 670, size: 11, font });
    p1.drawText(para3, { x: 72, y: 630, size: 11, font });
    p1.drawText(para4, { x: 72, y: 590, size: 11, font });
    p2.drawText(tail, { x: 72, y: 710, size: 11, font });
  }

  p1.drawLine({ start: { x: 72, y: 175 }, end: { x: 222, y: 175 }, thickness: 0.75 });
  p1.drawText(foot, { x: 72, y: 155, size: 10, font });

  return pdf.save();
}

async function buildDefinitionsPdf(splitOnRow4: boolean, editWord: boolean): Promise<Uint8Array> {
  const pdf = await PDFDocument.create();
  const font = await pdf.embedFont(StandardFonts.Helvetica);
  const bold = await pdf.embedFont(StandardFonts.HelveticaBold);

  const p1 = pdf.addPage([612, 792]);
  const p2 = pdf.addPage([612, 792]);

  p1.drawText('1. Definitions', { x: 72, y: 730, size: 12, font: bold });
  p1.drawText('"Affiliate"', { x: 72, y: 690, size: 10.5, font });
  p1.drawText('means any entity that directly or indirectly', { x: 220, y: 690, size: 10.5, font });
  p1.drawText('controls or is controlled by a party.', { x: 220, y: 675, size: 10.5, font });

  p1.drawText('"Agreement"', { x: 72, y: 650, size: 10.5, font });
  p1.drawText('means this Clinical Trial Agreement together', { x: 220, y: 650, size: 10.5, font });
  p1.drawText('with all Schedules attached hereto.', { x: 220, y: 635, size: 10.5, font });

  p1.drawText('"Business Day"', { x: 72, y: 610, size: 10.5, font });
  p1.drawText('means any day other than Saturday or Sunday', { x: 220, y: 610, size: 10.5, font });
  p1.drawText('when banks are open in London.', { x: 220, y: 595, size: 10.5, font });

  if (!splitOnRow4) {
    p1.drawText('"Confidential Info"', { x: 72, y: 570, size: 10.5, font });
    p1.drawText('shall mean all non-public information disclosed', { x: 220, y: 570, size: 10.5, font });
    p1.drawText('by either party hereunder.', { x: 220, y: 555, size: 10.5, font });
  } else {
    p2.drawText('"Confidential Info"', { x: 72, y: 720, size: 10.5, font });
    p2.drawText('shall mean all non-public information disclosed', { x: 220, y: 720, size: 10.5, font });
    p2.drawText('by either party hereunder.', { x: 220, y: 705, size: 10.5, font });
  }

  const dataWord = editWord ? 'recorded' : 'collected';
  p2.drawText('"Data"', { x: 72, y: 680, size: 10.5, font });
  p2.drawText(`means all clinical trial results ${dataWord}`, { x: 220, y: 680, size: 10.5, font });
  p2.drawText('during performance of the Study.', { x: 220, y: 665, size: 10.5, font });

  p2.drawText('"Effective Date"', { x: 72, y: 640, size: 10.5, font });
  p2.drawText('means the date of final execution.', { x: 220, y: 640, size: 10.5, font });

  p2.drawText('"Study"', { x: 72, y: 615, size: 10.5, font });
  p2.drawText('means the protocol specified in Schedule 1.', { x: 220, y: 615, size: 10.5, font });

  return pdf.save();
}

describe('redline-pdf-core WASM roundtrip', () => {
  it('separates footnotes and eliminates page-break reflow churn', async () => {
    const origBytes = await buildFootnoteReflowPdf(false);
    const modBytes = await buildFootnoteReflowPdf(true);

    const orig = JSON.parse(analyze_pdf(origBytes)) as PdfAnalysis;
    const mod = JSON.parse(analyze_pdf(modBytes)) as PdfAnalysis;

    expect(orig.doc.footnote_blocks).toHaveLength(1);
    expect(mod.doc.footnote_blocks).toHaveLength(1);

    const cmp = JSON.parse(
      compare_docs(JSON.stringify(orig.doc), JSON.stringify(mod.doc), null, null),
    ) as PdfCompareOutput;

    expect(cmp.counts.deletions).toBe(0);
    expect(cmp.counts.insertions).toBe(12);
    expect(cmp.footnote_hunks.every((h) => h.op === 'equal')).toBe(true);
    expect(cmp.body_blocks.length).toBeGreaterThan(0);
    expect(cmp.footnote_blocks.length).toBe(1);
  });

  it('keeps borderless 2-column definitions row-aligned across page breaks', async () => {
    const origBytes = await buildDefinitionsPdf(false, false);
    const modBytes = await buildDefinitionsPdf(true, true);

    const orig = JSON.parse(analyze_pdf(origBytes)) as PdfAnalysis;
    const mod = JSON.parse(analyze_pdf(modBytes)) as PdfAnalysis;

    const origRows = orig.doc.body_blocks.filter((b) => b.kind === 'TableRow');
    expect(origRows).toHaveLength(7);

    const cmp = JSON.parse(
      compare_docs(JSON.stringify(orig.doc), JSON.stringify(mod.doc), null, null),
    ) as PdfCompareOutput;

    expect(cmp.counts.deletions).toBe(1);
    expect(cmp.counts.insertions).toBe(1);
  });

  it('merges OCR pages, strips margins & OCR Page 24, ignores caps-only diff, pairs moves, and maps pages', async () => {
    const origPdf = await PDFDocument.create();
    const origFont = await origPdf.embedFont(StandardFonts.Helvetica);
    const op1 = origPdf.addPage([612, 792]);
    op1.drawText('THE ASSETS', { x: 72, y: 740, size: 13, font: origFont });
    op1.drawText('Section 1. Basic terms of sale and purchase.', { x: 72, y: 700, size: 11, font: origFont });
    op1.drawText('The Seller shall indemnify the Buyer against all losses.', { x: 72, y: 660, size: 11, font: origFont });
    op1.drawText('Version 1.5A25 of 79', { x: 72, y: 30, size: 9, font: origFont });
    const op2 = origPdf.addPage([612, 792]);
    op2.drawText('Section 2. Closing deliverables and escrow instructions.', { x: 72, y: 700, size: 11, font: origFont });
    op2.drawText('Version 1.5A26 of 79', { x: 72, y: 30, size: 9, font: origFont });
    origPdf.addPage([612, 792]); // blank scanned page 3 replaced by OCR

    const modPdf = await PDFDocument.create();
    const modFont = await modPdf.embedFont(StandardFonts.Helvetica);
    const mp1 = modPdf.addPage([612, 792]);
    mp1.drawText('The Assets', { x: 72, y: 740, size: 13, font: modFont });
    mp1.drawText('Section 1. Basic terms of sale and purchase.', { x: 72, y: 700, size: 11, font: modFont });
    mp1.drawText('Version 1.5A25 of 80', { x: 72, y: 30, size: 9, font: modFont });
    const mp2 = modPdf.addPage([612, 792]); // brand new inserted page
    mp2.drawText('Schedule A. Newly inserted patent schedule with distinct obligations.', { x: 72, y: 700, size: 11, font: modFont });
    mp2.drawText('Version 1.5A26 of 80', { x: 72, y: 30, size: 9, font: modFont });
    const mp3 = modPdf.addPage([612, 792]);
    mp3.drawText('Section 2. Closing deliverables and escrow instructions.', { x: 72, y: 700, size: 11, font: modFont });
    mp3.drawText('The Seller shall indemnify the Buyer against all losses.', { x: 72, y: 650, size: 11, font: modFont });
    mp3.drawText('Version 1.5A27 of 80', { x: 72, y: 30, size: 9, font: modFont });
    modPdf.addPage([612, 792]); // scanned page 4 corresponding to orig page 3

    const orig = JSON.parse(analyze_pdf(await origPdf.save())) as PdfAnalysis;
    const mod = JSON.parse(analyze_pdf(await modPdf.save())) as PdfAnalysis;

    const origOcr = [
      {
        page: 3,
        width_pt: 612,
        height_pt: 792,
        lines: [
          { text: 'Page 24', x: 280, y: 25, w: 50, h: 11, confidence: 0.99 },
          { text: 'Executed by authorized officers of both companies.', x: 72, y: 180, w: 320, h: 12, confidence: 0.98 },
        ],
      },
    ];
    const modOcr = [
      {
        page: 4,
        width_pt: 612,
        height_pt: 792,
        lines: [
          { text: 'Executed by authorized officers of both companies.', x: 72, y: 180, w: 320, h: 12, confidence: 0.98 },
        ],
      },
    ];

    const cmp = JSON.parse(
      compare_docs(
        JSON.stringify(orig.doc),
        JSON.stringify(mod.doc),
        JSON.stringify(origOcr),
        JSON.stringify(modOcr),
      ),
    ) as PdfCompareOutput;

    expect(cmp.counts.moves).toBe(1);
    expect(cmp.counts.deletions).toBe(0);
    // Only the newly inserted page 2 tokens ("Schedule A. Newly inserted patent schedule with distinct obligations.")
    expect(cmp.counts.insertions).toBe(11);

    const moveFrom = cmp.body_hunks.filter((h) => h.op === 'move_from');
    const moveTo = cmp.body_hunks.filter((h) => h.op === 'move_to');
    expect(moveFrom).toHaveLength(1);
    expect(moveTo).toHaveLength(1);
    expect(moveFrom[0]!.move_id).toBeTruthy();
    expect(moveFrom[0]!.move_id).toBe(moveTo[0]!.move_id);
    expect(moveFrom[0]!.orig_boxes.length).toBeGreaterThan(0);
    expect(moveTo[0]!.mod_boxes.length).toBeGreaterThan(0);

    expect(cmp.page_map).toEqual([
      { orig_page: 1, mod_page: 1, kind: 'matched' },
      { orig_page: null, mod_page: 2, kind: 'inserted_page' },
      { orig_page: 2, mod_page: 3, kind: 'matched' },
      { orig_page: 3, mod_page: 4, kind: 'matched' },
    ]);
  });
});
