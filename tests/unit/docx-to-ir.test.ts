import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import JSZip from 'jszip';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { beforeAll, describe, expect, it } from 'vitest';
import { docxToCanonicalIr } from '../../src/producer/docx-to-ir';
import { PdfCompareClient } from '../../src/producer/pdf-compare-client';
import type {
  CanonicalDoc,
  PdfAnalysis,
  PdfCompareOutput,
  PdfProducerRequest,
  PdfProducerResponse,
  VisualDiffBox,
} from '../../src/producer/pdf-protocol';
import initWasm, { analyze_pdf, compare_docs } from '../../src/producer/pdf-wasm/pdf_compare_wasm.js';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

beforeAll(async () => {
  const wasmPath = join(process.cwd(), 'src', 'producer', 'pdf-wasm', 'pdf_compare_wasm_bg.wasm');
  const wasmBytes = readFileSync(wasmPath);
  await initWasm({ module_or_path: wasmBytes });
});

async function makeZip(parts: Record<string, string>): Promise<Uint8Array> {
  const archive = new JSZip();
  for (const [name, content] of Object.entries(parts)) {
    archive.file(name, content);
  }
  return archive.generateAsync({ type: 'uint8array' });
}

describe('docxToCanonicalIr and PdfCompareClient', () => {
  it('resolves_numbering_caps_tables_footnotes_and_accepts_tracked_changes', async () => {
    const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W_NS}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:rPr><w:b/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="ClauseSub">
    <w:name w:val="heading 2"/>
  </w:style>
</w:styles>`;

    const numberingXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="${W_NS}">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1"/>
    </w:lvl>
    <w:lvl w:ilvl="1">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1.%2"/>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="2">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="lowerLetter"/>
      <w:lvlText w:val="(%1)"/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  <w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>
</w:numbering>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}" xmlns:mc="${MC_NS}">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Master Services Agreement</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:r><w:t>Definitions</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:r><w:rPr><w:b/><w:caps/></w:rPr><w:t>The Assets</w:t></w:r>
      <w:r><w:rPr><w:vanish/></w:rPr><w:t>HIDDEN VANISH TEXT</w:t></w:r>
      <w:r><w:t xml:space="preserve"> include </w:t></w:r>
      <w:del w:id="1" w:author="Editor"><w:r><w:delText>obsolete assets</w:delText></w:r></w:del>
      <w:ins w:id="2" w:author="Editor"><w:r><w:t>all ﬁnancial—obligations worth $30,000 (12.5%)</w:t></w:r></w:ins>
      <w:r><w:t>.</w:t></w:r>
      <w:r><w:footnoteReference w:id="1"/></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr>
      <w:r><w:t>First</w:t><w:tab/><w:t>sub-clause</w:t><w:br/><w:t>item.</w:t></w:r>
    </w:p>
    <w:p>
      <mc:AlternateContent>
        <mc:Choice Requires="wps">
          <w:r><w:t>PrimaryBox</w:t></w:r>
        </mc:Choice>
        <mc:Fallback>
          <w:r><w:t>DuplicateFallbackBox</w:t></w:r>
        </mc:Fallback>
      </mc:AlternateContent>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>“Affiliate”</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>means any controlling entity.</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>“Business Day”</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>means any weekday in London.</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

    const footnotesXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:footnotes xmlns:w="${W_NS}">
  <w:footnote w:type="separator" w:id="-1">
    <w:p><w:r><w:t>SEPARATOR_NOISE</w:t></w:r></w:p>
  </w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0">
    <w:p><w:r><w:t>CONTINUATION_SEPARATOR_NOISE</w:t></w:r></w:p>
  </w:footnote>
  <w:footnote w:id="1">
    <w:p>
      <w:r><w:footnoteRef/></w:r>
      <w:r><w:t xml:space="preserve"> Excluding </w:t></w:r>
      <w:del w:id="3" w:author="Editor"><w:r><w:delText>sales</w:delText></w:r></w:del>
      <w:ins w:id="4" w:author="Editor"><w:r><w:t>value added</w:t></w:r></w:ins>
      <w:r><w:t xml:space="preserve"> tax.</w:t></w:r>
    </w:p>
  </w:footnote>
</w:footnotes>`;

    const headerXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:hdr xmlns:w="${W_NS}">
  <w:p><w:r><w:t>CONFIDENTIAL RUNNING HEADER</w:t></w:r></w:p>
</w:hdr>`;

    const docxBytes = await makeZip({
      'word/styles.xml': stylesXml,
      'word/numbering.xml': numberingXml,
      'word/document.xml': documentXml,
      'word/footnotes.xml': footnotesXml,
      'word/header1.xml': headerXml,
    });

    const doc = await docxToCanonicalIr(docxBytes);

    expect(doc.source_kind).toBe('Docx');
    expect(doc.page_count).toBe(1);
    expect(doc.stripped_margins).toBe(0);

    expect(doc.body_blocks[0]?.kind).toBe('Heading');
    expect(doc.body_blocks[0]?.level).toBe(1);
    expect(doc.body_blocks[0]?.tokens.map((t) => t.raw)).toEqual(['Master', 'Services', 'Agreement']);

    // Paragraph 2 has resolved numbering "1"
    expect(doc.body_blocks[1]?.tokens.map((t) => t.raw)).toEqual(['1', 'Definitions']);

    // Paragraph 3 has resolved numbering "1.1", bold+caps preserved, vanish removed, tracked changes accepted
    const p3Tokens = doc.body_blocks[2]!.tokens;
    const p3Raws = p3Tokens.map((t) => t.raw);
    expect(p3Raws).toEqual([
      '1.1',
      'The',
      'Assets',
      'include',
      'all',
      'financial-obligations',
      'worth',
      '$',
      '30,000',
      '(',
      '12.5',
      '%',
      ')',
      '.',
    ]);
    const assetsTok = p3Tokens.find((t) => t.norm === 'assets');
    expect(assetsTok).toMatchObject({
      raw: 'Assets',
      norm: 'assets',
      caps: true,
      bold: true,
      italic: false,
      source: 'Docx',
      page: 1,
      x: 0,
      y: 0,
      w: 0,
      h: 0,
      confidence: 1,
    });
    expect(p3Tokens.find((t) => t.norm === 'the')?.caps).toBe(true);
    expect(p3Tokens.find((t) => t.norm === 'include')?.caps).toBe(false);

    // Paragraph 4 has resolved "(a)" and tab/br treated as word boundaries
    expect(doc.body_blocks[3]?.tokens.map((t) => t.raw)).toEqual([
      '(',
      'a',
      ')',
      'First',
      'sub-clause',
      'item',
      '.',
    ]);

    // mc:AlternateContent keeps only Choice
    expect(doc.body_blocks[4]?.tokens.map((t) => t.raw)).toEqual(['PrimaryBox']);

    // Table rows preserved in order with 2 cells each
    const tableRows = doc.body_blocks.filter((b) => b.kind === 'TableRow');
    expect(tableRows).toHaveLength(2);
    expect(tableRows[0]?.cells).toHaveLength(2);
    expect(tableRows[0]?.cells?.[0]?.map((t) => t.raw)).toEqual(['"', 'Affiliate', '"']);
    expect(tableRows[0]?.cells?.[1]?.map((t) => t.raw)).toEqual([
      'means',
      'any',
      'controlling',
      'entity',
      '.',
    ]);
    expect(tableRows[0]?.tokens.length).toBe(
      (tableRows[0]?.cells?.[0]?.length ?? 0) + (tableRows[0]?.cells?.[1]?.length ?? 0),
    );

    // Excludes vanish, deleted text, fallback duplicate, and headers
    const allBodyRaw = doc.body_blocks.flatMap((b) => b.tokens.map((t) => t.raw));
    for (const forbidden of ['HIDDEN', 'VANISH', 'obsolete', 'DuplicateFallbackBox', 'CONFIDENTIAL', 'RUNNING']) {
      expect(allBodyRaw).not.toContain(forbidden);
    }

    // Footnotes skip -1/0 separators, accept tracked changes, route to footnote_blocks
    expect(doc.footnote_blocks).toHaveLength(1);
    const footRaws = doc.footnote_blocks[0]!.tokens.map((t) => t.raw);
    expect(footRaws).toEqual(['1', 'Excluding', 'value', 'added', 'tax', '.']);
    expect(footRaws).not.toContain('SEPARATOR_NOISE');
    expect(footRaws).not.toContain('CONTINUATION_SEPARATOR_NOISE');
    expect(footRaws).not.toContain('sales');

    // raw_tokens sums body + footnote tokens
    const expectedRawTokens = [...doc.body_blocks, ...doc.footnote_blocks].reduce(
      (acc, b) => acc + b.tokens.length,
      0,
    );
    expect(doc.raw_tokens).toBe(expectedRawTokens);
  });

  it('reversed_word_vs_pdf_directionality_preserves_polarity', async () => {
    const origPdf = await PDFDocument.create();
    const font = await origPdf.embedFont(StandardFonts.Helvetica);
    const page = origPdf.addPage([612, 792]);
    page.drawText('THE ASSETS', { x: 72, y: 740, size: 13, font });
    page.drawText('Section 1. Basic terms of sale and purchase.', { x: 72, y: 700, size: 11, font });
    const origAnalysis = JSON.parse(analyze_pdf(await origPdf.save())) as PdfAnalysis;

    const modDocxBytes = await makeZip({
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:p><w:r><w:rPr><w:caps/></w:rPr><w:t>The Assets</w:t></w:r></w:p>
    <w:p><w:r><w:t>Section 1. Basic terms of sale and purchase.</w:t></w:r></w:p>
    <w:p><w:ins w:id="1" w:author="Reviewer"><w:r><w:t>Seller shall deliver closing certificates promptly.</w:t></w:r></w:ins></w:p>
  </w:body>
</w:document>`,
    });
    const modDocx = await docxToCanonicalIr(modDocxBytes);

    const cmp = JSON.parse(
      compare_docs(JSON.stringify(origAnalysis.doc), JSON.stringify(modDocx), null, null),
    ) as PdfCompareOutput;

    expect(cmp.counts.deletions).toBe(0);
    expect(cmp.counts.insertions).toBe(7); // Seller shall deliver closing certificates promptly .
    const inserted = cmp.body_hunks.filter((h) => h.op === 'insert');
    expect(inserted).toHaveLength(1);
    expect(inserted[0]?.text).toBe('Seller shall deliver closing certificates promptly.');
    expect(cmp.body_hunks.some((h) => h.op === 'delete')).toBe(false);
    // Pure <w:caps/> ("THE ASSETS" vs "The Assets") produces 0 spurious changes
    expect(cmp.body_hunks[0]?.op).toBe('equal');
    expect(cmp.body_hunks[0]?.normalized).toContain('the assets');
  });

  it('docx_cross_compare_with_identical_pdf_matches_cleanly', async () => {
    const pdf = await PDFDocument.create();
    const font = await pdf.embedFont(StandardFonts.Helvetica);
    const bold = await pdf.embedFont(StandardFonts.HelveticaBold);
    const p1 = pdf.addPage([612, 792]);

    p1.drawText('1.1 Definitions', { x: 72, y: 730, size: 12, font: bold });
    p1.drawText('"Affiliate"', { x: 72, y: 690, size: 10.5, font });
    p1.drawText('means any entity that directly controls a party.', { x: 220, y: 690, size: 10.5, font });
    p1.drawText('"Agreement"', { x: 72, y: 660, size: 10.5, font });
    p1.drawText('means this contract together with all schedules.', { x: 220, y: 660, size: 10.5, font });
    p1.drawLine({ start: { x: 72, y: 175 }, end: { x: 222, y: 175 }, thickness: 0.75 });
    p1.drawText('1 Drafting Note: All terms survive closing.', { x: 72, y: 155, size: 9, font });

    const pdfAnalysis = JSON.parse(analyze_pdf(await pdf.save())) as PdfAnalysis;

    const docxBytes = await makeZip({
      'word/numbering.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="${W_NS}">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>
    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`,
      'word/document.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:r><w:t>Definitions</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>"Affiliate"</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>means any entity that directly controls a party.</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>"Agreement"</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>means this contract together with all schedules.</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`,
      'word/footnotes.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:footnotes xmlns:w="${W_NS}">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:t>sep</w:t></w:r></w:p></w:footnote>
  <w:footnote w:id="1"><w:p><w:r><w:t>Drafting Note: All terms survive closing.</w:t></w:r></w:p></w:footnote>
</w:footnotes>`,
    });

    const docxDoc = await docxToCanonicalIr(docxBytes);
    const cmpDocxToPdf = JSON.parse(
      compare_docs(JSON.stringify(docxDoc), JSON.stringify(pdfAnalysis.doc), null, null),
    ) as PdfCompareOutput;
    expect(cmpDocxToPdf.counts.insertions).toBe(0);
    expect(cmpDocxToPdf.counts.deletions).toBe(0);

    const cmpPdfToDocx = JSON.parse(
      compare_docs(JSON.stringify(pdfAnalysis.doc), JSON.stringify(docxDoc), null, null),
    ) as PdfCompareOutput;
    expect(cmpPdfToDocx.counts.insertions).toBe(0);
    expect(cmpPdfToDocx.counts.deletions).toBe(0);
  });

  it('throws clear error when word/document.xml is missing', async () => {
    const badZip = await makeZip({ '[Content_Types].xml': '<Types/>' });
    await expect(docxToCanonicalIr(badZip)).rejects.toThrow(/word\/document\.xml/i);
  });

  it('PdfCompareClient initializes worker lazily, transfers copies, and exports VisualDiffBox type', async () => {
    let workerCreated = 0;
    const transferredLengths: number[] = [];
    const requestsSeen: PdfProducerRequest[] = [];

    class FakeWorker {
      onmessage: ((event: MessageEvent<PdfProducerResponse>) => void) | null = null;
      onerror: ((event: ErrorEvent) => void) | null = null;
      onmessageerror: ((event: MessageEvent) => void) | null = null;
      terminated = false;

      postMessage(message: PdfProducerRequest, transfer?: Transferable[]): void {
        requestsSeen.push(message);
        transferredLengths.push(transfer?.length ?? 0);
        queueMicrotask(() => {
          if (this.terminated) return;
          if (message.type === 'analyze-pdf') {
            const analysis: PdfAnalysis = {
              doc: {
                source_kind: 'Pdf',
                page_count: 1,
                body_blocks: [],
                footnote_blocks: [],
                stripped_margins: 0,
                raw_tokens: 0,
              },
              pages_needing_ocr: [],
              visual_fingerprints: [{ page: 1, digest: 'abc', has_raster_or_vector: false }],
              has_tr3_pages: false,
              table_pages: [],
              multi_column_pages: [],
            };
            this.onmessage?.({ data: { type: 'pdf-analyzed', id: message.id, analysis } } as MessageEvent<PdfProducerResponse>);
          } else if (message.type === 'extract-docx-ir') {
            const doc: CanonicalDoc = {
              source_kind: 'Docx',
              page_count: 1,
              body_blocks: [],
              footnote_blocks: [],
              stripped_margins: 0,
              raw_tokens: 0,
            };
            this.onmessage?.({ data: { type: 'docx-ir-extracted', id: message.id, doc } } as MessageEvent<PdfProducerResponse>);
          } else if (message.type === 'compare-ir') {
            const output: PdfCompareOutput = {
              orig_tokens: 0,
              mod_tokens: 0,
              body_hunks: [],
              footnote_hunks: [],
              counts: { insertions: 0, deletions: 0, moves: 0 },
              page_map: [],
              body_blocks: [],
              footnote_blocks: [],
            };
            this.onmessage?.({ data: { type: 'ir-compared', id: message.id, output } } as MessageEvent<PdfProducerResponse>);
          }
        });
      }

      terminate(): void {
        this.terminated = true;
      }
    }

    const client = new PdfCompareClient(() => {
      workerCreated += 1;
      return new FakeWorker() as unknown as Worker;
    });

    // Must remain lazy until first operation
    expect(workerCreated).toBe(0);

    const pdfBytes = new Uint8Array([1, 2, 3, 4]);
    const analysis = await client.analyzePdf(pdfBytes);
    expect(workerCreated).toBe(1);
    expect(analysis.doc.source_kind).toBe('Pdf');
    expect(pdfBytes.byteLength).toBe(4); // caller buffer preserved

    const docxBytes = new Uint8Array([5, 6, 7]);
    const doc = await client.extractDocxIr(docxBytes);
    expect(workerCreated).toBe(1); // reused
    expect(doc.source_kind).toBe('Docx');
    expect(docxBytes.byteLength).toBe(3);

    const compared = await client.compareIr({ orig: doc, modified: doc });
    expect(compared.counts.insertions).toBe(0);
    expect(transferredLengths).toEqual([1, 1, 0]);
    expect(requestsSeen.map((r) => r.type)).toEqual(['analyze-pdf', 'extract-docx-ir', 'compare-ir']);

    const vbox: VisualDiffBox = { orig_page: 1, mod_page: 1, bbox: { x: 1, y: 2, w: 3, h: 4 }, changed_pixel_count: 10 };
    expect(vbox.changed_pixel_count).toBe(10);

    client.terminate();
    await expect(client.analyzePdf(pdfBytes)).rejects.toThrow(/stopped/i);
  });

  it('handles custom heading styles, endnotes, nested tables, textboxes, and mixed-case entries', async () => {
    const docxBytes = await makeZip({
      'word/Styles.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W_NS}">
  <w:style w:type="paragraph" w:styleId="ClauseSub">
    <w:name w:val="heading 2"/>
  </w:style>
</w:styles>`,
      'word/Numbering.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:numbering xmlns:w="${W_NS}">
  <w:abstractNum w:abstractNumId="1">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>`,
      'word/Document.XML': `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}" xmlns:mc="${MC_NS}">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="ClauseSub"/></w:pPr>
      <w:r><w:t>Subheading</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
      <w:r>
        <mc:AlternateContent>
          <mc:Choice Requires="wps">
            <w:drawing><w:txbxContent><w:p>
              <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
              <w:r><w:t>BoxItem</w:t></w:r>
            </w:p></w:txbxContent></w:drawing>
          </mc:Choice>
          <mc:Fallback>
            <w:pict><w:txbxContent><w:p>
              <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
              <w:r><w:t>LegacyFallbackBox</w:t></w:r>
            </w:p></w:txbxContent></w:pict>
          </mc:Fallback>
        </mc:AlternateContent>
      </w:r>
      <w:r><w:t>AfterBox</w:t><w:endnoteReference w:id="2"/></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p><w:r><w:t>Outer</w:t></w:r></w:p>
          <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        </w:tc>
        <w:tc><w:p><w:r><w:t>Right</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`,
      'word/endnotes.xml': `<?xml version="1.0" encoding="UTF-8"?>
<w:endnotes xmlns:w="${W_NS}">
  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:t>END_SEP</w:t></w:r></w:p></w:endnote>
  <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:t>END_CONT</w:t></w:r></w:p></w:endnote>
  <w:endnote w:id="2"><w:p><w:r><w:t>1.5% late fee applies.</w:t></w:r></w:p></w:endnote>
</w:endnotes>`,
    });

    const doc = await docxToCanonicalIr(docxBytes);
    expect(doc.body_blocks[0]?.kind).toBe('Heading');
    expect(doc.body_blocks[0]?.level).toBe(2);

    // BoxItem counted first as "1", AfterBox counted second as "2"; LegacyFallbackBox skipped
    expect(doc.body_blocks[1]?.tokens.map((t) => t.raw)).toEqual(['1', 'BoxItem']);
    expect(doc.body_blocks[2]?.tokens.map((t) => t.raw)).toEqual(['2', 'AfterBox']);

    const row = doc.body_blocks.find((b) => b.kind === 'TableRow');
    expect(row?.cells?.[0]?.map((t) => t.raw)).toEqual(['Outer', 'Nested']);
    expect(row?.cells?.[1]?.map((t) => t.raw)).toEqual(['Right']);

    // Endnote id=2 referenced first in body becomes display id "1", and "1.5%" is NOT mistaken for prefix "1."
    expect(doc.footnote_blocks).toHaveLength(1);
    expect(doc.footnote_blocks[0]?.tokens.map((t) => t.raw)).toEqual(['1', '1.5', '%', 'late', 'fee', 'applies', '.']);
  });

  it('PdfCompareClient handles failed messages, worker crashes with respawn, and respawn throw', async () => {
    let workerCount = 0;
    const workers: {
      terminated: boolean;
      onmessage: ((e: MessageEvent<PdfProducerResponse>) => void) | null;
      onerror: ((e: ErrorEvent) => void) | null;
      onmessageerror: ((e: MessageEvent) => void) | null;
    }[] = [];

    const client = new PdfCompareClient(() => {
      workerCount += 1;
      if (workerCount === 3) throw new Error('respawn failed');
      const w = {
        terminated: false,
        onmessage: null as ((e: MessageEvent<PdfProducerResponse>) => void) | null,
        onerror: null as ((e: ErrorEvent) => void) | null,
        onmessageerror: null as ((e: MessageEvent) => void) | null,
        postMessage(req: PdfProducerRequest): void {
          if (req.type === 'extract-docx-ir') {
            queueMicrotask(() => {
              this.onmessage?.({
                data: { type: 'failed', id: req.id, message: 'bad docx' },
              } as unknown as MessageEvent<PdfProducerResponse>);
            });
          } else if (req.type === 'compare-ir') {
            queueMicrotask(() => {
              this.onmessage?.({
                data: {
                  type: 'ir-compared',
                  id: req.id,
                  output: {
                    orig_tokens: 0,
                    mod_tokens: 0,
                    body_hunks: [],
                    footnote_hunks: [],
                    counts: { insertions: 0, deletions: 0, moves: 0 },
                    page_map: [],
                    body_blocks: [],
                    footnote_blocks: [],
                  },
                },
              } as unknown as MessageEvent<PdfProducerResponse>);
            });
          }
        },
        terminate(): void {
          this.terminated = true;
        },
      };
      workers.push(w);
      return w as unknown as Worker;
    });

    await expect(client.extractDocxIr(new Uint8Array([1]))).rejects.toThrow('bad docx');

    const emptyDoc: CanonicalDoc = {
      source_kind: 'Docx',
      page_count: 1,
      body_blocks: [],
      footnote_blocks: [],
      stripped_margins: 0,
      raw_tokens: 0,
    };

    const crashPromise = client.analyzePdf(new Uint8Array([1]));
    workers[0]!.onerror?.({ message: 'wasm trap' } as ErrorEvent);
    await expect(crashPromise).rejects.toThrow('wasm trap');
    expect(workers[0]!.terminated).toBe(true);

    // Respawns worker #2 cleanly
    const cmpRes = await client.compareIr({
      orig: emptyDoc,
      modified: emptyDoc,
      origOcr: [{ page: 1, width_pt: 612, height_pt: 792, lines: [] }],
    });
    expect(cmpRes.counts.moves).toBe(0);
    expect(workers).toHaveLength(2);

    // messageerror terminates worker #2, then worker #3 throw rejects cleanly asynchronously
    const msgErrPromise = client.analyzePdf(new Uint8Array([2]));
    workers[1]!.onmessageerror?.({} as MessageEvent);
    await expect(msgErrPromise).rejects.toThrow(/unreadable/i);
    await expect(client.analyzePdf(new Uint8Array([3]))).rejects.toThrow('respawn failed');
  });

  it('extracts_typography_page_geometry_alignment_and_indents', async () => {
    const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W_NS}">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="center"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>MASTER SERVICES AGREEMENT</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
      <w:r><w:t>(a) Indented sub-clause.</w:t></w:r>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`;

    const bytes = await makeZip({
      'word/styles.xml': stylesXml,
      'word/document.xml': documentXml,
    });
    const ir = await docxToCanonicalIr(bytes);
    expect(ir.typography?.body_font_family).toBe('Arial');
    expect(ir.typography?.body_font_size_pt).toBe(11);
    expect(ir.typography?.page_width_pt).toBe(612);
    expect(ir.typography?.margin_left_pt).toBe(72);
    expect(ir.body_blocks[0]?.align).toBe('center');
    expect(ir.body_blocks[0]?.font_size_pt).toBe(14);
    expect(ir.body_blocks[1]?.indent_left_pt).toBe(36);
    expect(ir.body_blocks[1]?.first_line_indent_pt).toBe(-18);
  });
});
