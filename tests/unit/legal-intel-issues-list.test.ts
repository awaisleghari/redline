import JSZip from 'jszip';
import { PDFDocument, StandardFonts } from 'pdf-lib';
import { describe, expect, it } from 'vitest';
import {
  analyzeLegalInsights,
  appendInsightsAppendixToPdf,
  buildIssuesList,
  buildIssuesListCsv,
  buildIssuesListCsvBytes,
  buildIssuesListDocx,
  type LegalInsightsDoc,
} from '../../src/producer/legal-intel';

function sampleDoc(): LegalInsightsDoc {
  return {
    meta: {
      originalName: 'MSA v1.docx',
      modifiedName: 'MSA v2.docx',
      comparedAt: '21 December 2026 at 18:30 (UTC-05:00)',
      pairKind: 'docx-docx',
    },
    blocks: [
      { index: 0, kind: 'heading', page: 2, spans: [{ op: 'equal', text: 'Section 1.1 Definitions' }] },
      {
        index: 1,
        kind: 'paragraph',
        page: 2,
        spans: [
          { op: 'equal', text: '"Material Adverse Effect" means any event that ' },
          { op: 'delete', text: 'materially', stopId: 1 },
          { op: 'insert', text: 'reasonably could', stopId: 2 },
          { op: 'equal', text: ' impair the Business.' },
        ],
      },
      { index: 2, kind: 'heading', page: 5, spans: [{ op: 'equal', text: 'Section 4.1 Payment Terms' }] },
      {
        index: 3,
        kind: 'paragraph',
        page: 5,
        spans: [
          { op: 'equal', text: 'Fees are payable within ' },
          { op: 'delete', text: '30', stopId: 3 },
          { op: 'insert', text: '60', stopId: 4 },
          { op: 'equal', text: ' days.' },
        ],
      },
      {
        index: 4,
        kind: 'paragraph',
        page: 5,
        spans: [
          { op: 'equal', text: 'Liability cap is ' },
          { op: 'delete', text: '$300,000', stopId: 5 },
          { op: 'insert', text: '$500,000', stopId: 6 },
          { op: 'equal', text: '.' },
        ],
      },
      // Punctuation-only edit in its own clause
      { index: 5, kind: 'heading', page: 7, spans: [{ op: 'equal', text: 'Section 6.1 Notices' }] },
      {
        index: 6,
        kind: 'paragraph',
        page: 7,
        spans: [
          { op: 'equal', text: 'All notices shall be in writing' },
          { op: 'delete', text: ',', stopId: 7 },
          { op: 'insert', text: ';', stopId: 8 },
          { op: 'equal', text: ' sent by email.' },
        ],
      },
      // Unchanged clause containing ripple usage + broken cross-ref
      { index: 7, kind: 'heading', page: 9, spans: [{ op: 'equal', text: 'Section 8.1 Survival' }] },
      {
        index: 8,
        kind: 'paragraph',
        page: 9,
        spans: [
          { op: 'equal', text: 'No Material Adverse Effect applies. See Section 9.9.' },
        ],
      },
      // Footnote edit
      {
        index: 9,
        kind: 'footnote',
        page: 9,
        spans: [
          { op: 'equal', text: '1 Excludes ' },
          { op: 'insert', text: 'indirect', stopId: 9 },
          { op: 'equal', text: ' taxes.' },
        ],
      },
    ],
  };
}

describe('buildIssuesList', () => {
  it('groups consecutive changed blocks under the same clause, tags findings, and filters punctuation-only rows in material mode', () => {
    const doc = sampleDoc();
    const report = analyzeLegalInsights(doc);

    const all = buildIssuesList(doc, report, { filter: 'all', meta: doc.meta });
    expect(all.totalRows).toBe(4);
    expect(all.materialRows).toBe(3);
    expect(all.skippedMinorRows).toBe(0);

    // Consecutive edits in Section 4.1 collapse into 1 logical row with both tags
    const sec41 = all.rows.find((r) => r.clauseLabel.includes('Section 4.1'))!;
    expect(sec41.tags).toContain('Deadline / Time');
    expect(sec41.tags).toContain('Dollar Figure');
    expect(sec41.originalText).toContain('30 days');
    expect(sec41.originalText).toContain('$300,000');
    expect(sec41.modifiedText).toContain('60 days');
    expect(sec41.modifiedText).toContain('$500,000');

    // Defined term edit tagged
    const sec11 = all.rows.find((r) => r.clauseLabel.includes('Section 1.1'))!;
    expect(sec11.tags).toContain('Defined Term');

    // Punctuation-only row tagged correctly
    const sec61 = all.rows.find((r) => r.clauseLabel.includes('Section 6.1'))!;
    expect(sec61.tags).toEqual(['Punctuation / Spacing']);
    expect(sec61.isMinor).toBe(true);

    // Footnote kept separate
    expect(all.rows.some((r) => r.clauseLabel === 'Footnote 1')).toBe(true);

    // Material mode drops Section 6.1 punctuation-only row
    const material = buildIssuesList(doc, report, { filter: 'material', meta: doc.meta });
    expect(material.rows).toHaveLength(3);
    expect(material.skippedMinorRows).toBe(1);
    expect(material.rows.some((r) => r.clauseLabel.includes('Section 6.1'))).toBe(false);
    expect(material.rows.map((r) => r.itemNumber)).toEqual([1, 2, 3]);
  });
});

describe('buildIssuesListDocx', () => {
  it('generates a landscape 5-column OOXML DOCX with Litera colors, repeating header, cover metadata, and zero tracked changes', async () => {
    const doc = sampleDoc();
    const report = analyzeLegalInsights(doc);
    const summary = buildIssuesList(doc, report, { filter: 'material', meta: doc.meta });
    const bytes = await buildIssuesListDocx(summary);

    const zip = await JSZip.loadAsync(bytes);
    expect(zip.file('word/document.xml')).toBeTruthy();
    expect(zip.file('word/styles.xml')).toBeTruthy();

    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('w:orient="landscape"');
    expect(xml).toContain('w:w="15840"');
    expect(xml).toContain('w:h="12240"');
    expect(xml).toContain('<w:tblHeader/>');
    expect(xml).toContain('MSA v1.docx');
    expect(xml).toContain('MSA v2.docx');
    expect(xml).toContain('Item #');
    expect(xml).toContain('Clause &amp; Page');
    expect(xml).toContain('Summary of Change (Redlined)');
    expect(xml).toContain('Category Tags');
    expect(xml).toContain('Client / Counsel Response');
    // Litera formatting colors present
    expect(xml).toContain('0000FF');
    expect(xml).toContain('FF0000');
    // Zero tracked changes (avoid matching border tags like <w:insideH>)
    expect(xml).not.toMatch(/<w:ins(?:\s|>|\/)/);
    expect(xml).not.toMatch(/<w:del(?:\s|>|\/)/);
  });

  it('handles empty 0-row Issues List cleanly', async () => {
    const emptyDoc: LegalInsightsDoc = { blocks: [], meta: { originalName: 'a.docx', modifiedName: 'b.docx' } };
    const report = analyzeLegalInsights(emptyDoc);
    const summary = buildIssuesList(emptyDoc, report, { filter: 'all', meta: emptyDoc.meta });
    const bytes = await buildIssuesListDocx(summary);
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('No changes');
  });
});

describe('buildIssuesListCsv', () => {
  it('emits UTF-8 BOM, RFC-4180 escaping, and neutralizes formula injection characters', () => {
    const doc: LegalInsightsDoc = {
      meta: { originalName: 'a.docx', modifiedName: 'b.docx' },
      blocks: [
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'delete', text: '=CMD("calc")', stopId: 1 },
            { op: 'insert', text: '+100, "quoted"\nline2', stopId: 2 },
          ],
        },
        {
          index: 1,
          kind: 'heading',
          page: 2,
          spans: [{ op: 'equal', text: '2. Next Clause' }],
        },
        {
          index: 2,
          kind: 'paragraph',
          page: 2,
          spans: [
            { op: 'insert', text: '@SUM(A1:A2)', stopId: 3 },
          ],
        },
      ],
    };
    const report = analyzeLegalInsights(doc);
    const summary = buildIssuesList(doc, report, { filter: 'all', meta: doc.meta });
    const csv = buildIssuesListCsv(summary);
    expect(csv.startsWith('\uFEFF')).toBe(true);
    expect(csv).toContain('Item #,Clause,Page,Original,Modified,Category Tags,Status / Client Notes');
    // OWASP formula-injection neutralization: leading '=','+','@' prefixed with single quote
    expect(csv).toContain(`"'=CMD(""calc"")"`);
    expect(csv).toContain(`"'+100, ""quoted""\nline2"`);
    expect(csv).toContain(`,'@SUM(A1:A2),`);

    const bytes = buildIssuesListCsvBytes(summary);
    expect(bytes[0]).toBe(0xef);
    expect(bytes[1]).toBe(0xbb);
    expect(bytes[2]).toBe(0xbf);
  });
});

describe('appendInsightsAppendixToPdf', () => {
  it('appends a Legal Insights summary page after the last page without altering existing pages', async () => {
    const basePdf = await PDFDocument.create();
    const font = await basePdf.embedFont(StandardFonts.Helvetica);
    const p1 = basePdf.addPage([612, 792]);
    p1.drawText('Original Redline Page 1', { x: 72, y: 720, size: 14, font });
    const p2 = basePdf.addPage([612, 792]);
    p2.drawText('Original Redline Page 2', { x: 72, y: 720, size: 14, font });
    const baseBytes = await basePdf.save();

    const doc = sampleDoc();
    const report = analyzeLegalInsights(doc);
    const mergedBytes = await appendInsightsAppendixToPdf(baseBytes, report, doc.meta);

    const reloaded = await PDFDocument.load(mergedBytes);
    expect(reloaded.getPageCount()).toBeGreaterThanOrEqual(3);
    // Original page dimensions preserved
    expect(reloaded.getPage(0).getSize()).toEqual({ width: 612, height: 792 });
    expect(reloaded.getPage(1).getSize()).toEqual({ width: 612, height: 792 });
  });

  it('appends a clean empty-state summary page when there are zero findings', async () => {
    const basePdf = await PDFDocument.create();
    basePdf.addPage([612, 792]);
    const baseBytes = await basePdf.save();
    const emptyReport = analyzeLegalInsights({ blocks: [] });
    const mergedBytes = await appendInsightsAppendixToPdf(baseBytes, emptyReport);
    const reloaded = await PDFDocument.load(mergedBytes);
    expect(reloaded.getPageCount()).toBe(2);
  });

  it('wraps long unbroken filenames/identifiers inside the page margins', async () => {
    const basePdf = await PDFDocument.create();
    basePdf.addPage([612, 792]);
    const baseBytes = await basePdf.save();

    const longName = `VERY_LONG_UNBROKEN_${'SEGMENT_'.repeat(30)}END.docx`;
    const doc: LegalInsightsDoc = {
      meta: { originalName: longName, modifiedName: 'modified.docx' },
      blocks: [
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'delete', text: 'Amount $100', stopId: 1 },
            { op: 'insert', text: 'Amount $200', stopId: 2 },
          ],
        },
      ],
    };
    const mergedBytes = await appendInsightsAppendixToPdf(baseBytes, analyzeLegalInsights(doc), doc.meta);
    const reloaded = await PDFDocument.load(mergedBytes);
    expect(reloaded.getPageCount()).toBeGreaterThanOrEqual(2);
  });
});

describe('Issues List review regressions', () => {
  it('keeps operator and currency edits in material mode and skips normalized-identical typography edits', () => {
    const doc: LegalInsightsDoc = {
      meta: { originalName: 'a.docx', modifiedName: 'b.docx' },
      blocks: [
        { index: 0, kind: 'heading', page: 1, spans: [{ op: 'equal', text: '1. Thresholds' }] },
        {
          index: 1,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'equal', text: 'ratio ' },
            { op: 'delete', text: '>=', stopId: 1 },
            { op: 'insert', text: '<=', stopId: 2 },
            { op: 'equal', text: ' 2' },
          ],
        },
        { index: 2, kind: 'heading', page: 2, spans: [{ op: 'equal', text: '2. Margin' }] },
        {
          index: 3,
          kind: 'paragraph',
          page: 2,
          spans: [
            { op: 'equal', text: 'margin ' },
            { op: 'delete', text: '+5', stopId: 3 },
            { op: 'insert', text: '-5', stopId: 4 },
          ],
        },
        { index: 4, kind: 'heading', page: 3, spans: [{ op: 'equal', text: '3. Typography Only' }] },
        {
          index: 5,
          kind: 'paragraph',
          page: 3,
          spans: [
            { op: 'equal', text: 'term ' },
            { op: 'delete', text: '\u201Calpha\u201D', stopId: 5 },
            { op: 'insert', text: '"alpha"', stopId: 6 },
          ],
        },
      ],
    };
    const report = analyzeLegalInsights(doc);
    const material = buildIssuesList(doc, report, { filter: 'material', meta: doc.meta });
    expect(material.rows.some((r) => r.clauseLabel.includes('Thresholds'))).toBe(true);
    expect(material.rows.some((r) => r.clauseLabel.includes('Margin'))).toBe(true);
    expect(material.rows.some((r) => r.clauseLabel.includes('Typography Only'))).toBe(false);

    const all = buildIssuesList(doc, report, { filter: 'all', meta: doc.meta });
    expect(all.rows.some((r) => r.clauseLabel.includes('Typography Only'))).toBe(false);
  });

  it('neutralizes embedded line-start formulas and whitespace-prefixed formulas in CSV', () => {
    const doc: LegalInsightsDoc = {
      meta: { originalName: 'a.docx', modifiedName: 'b.docx' },
      blocks: [
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'delete', text: '=1+1', stopId: 1 },
            { op: 'insert', text: 'line1\n=CMD("x")', stopId: 2 },
          ],
        },
      ],
    };
    const csv = buildIssuesListCsv(buildIssuesList(doc, analyzeLegalInsights(doc), { filter: 'all', meta: doc.meta }));
    expect(csv).toContain(`line1\n'=CMD(""x"")`);
    expect(csv).toContain(`,'=1+1,`);
  });

  it('normalizes CRLF inside DOCX spans and distinguishes move_from/move_to in footer legend', async () => {
    const doc: LegalInsightsDoc = {
      meta: { originalName: 'a.docx', modifiedName: 'b.docx' },
      blocks: [
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'delete', text: 'old\r\nline', stopId: 1 },
            { op: 'insert', text: 'new\rline', stopId: 2 },
          ],
        },
      ],
    };
    const bytes = await buildIssuesListDocx(buildIssuesList(doc, analyzeLegalInsights(doc), { filter: 'all', meta: doc.meta }));
    const zip = await JSZip.loadAsync(bytes);
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).not.toContain('\r');
    expect(xml).toContain('green double strikethrough');
    expect(xml).toContain('green double underline');
  });

  it('quotes no number that Word counts itself, old or new, and names a deleted clause by its old number', () => {
    const doc: LegalInsightsDoc = {
      blocks: [
        { index: 0, kind: 'paragraph', page: 1, spans: [{ op: 'equal', text: '1. ', isAutoNumber: true }, { op: 'equal', text: 'Notices are in writing.' }] },
        { index: 1, kind: 'paragraph', page: 1, spans: [{ op: 'delete', text: '2. ', isOldNumber: true, stopId: 1 }, { op: 'equal', text: 'Fees are ' }, { op: 'delete', text: '$5', stopId: 2 }, { op: 'insert', text: '$6', stopId: 3 }] },
        { index: 2, kind: 'paragraph', page: 1, spans: [{ op: 'delete', text: '3. ', isAutoNumber: true, stopId: 4 }, { op: 'delete', text: 'Interest is due.', stopId: 4 }] },
      ],
    };
    const { rows } = buildIssuesList(doc, analyzeLegalInsights(doc));
    expect(rows.map((row) => [row.originalText, row.modifiedText])).toContainEqual(['Interest is due.', '']);
    expect(rows.map((row) => row.originalText).join(' ')).not.toMatch(/[123]\. /);
    expect(rows.flatMap((row) => row.spans).some((span) => span.isAutoNumber || span.isOldNumber)).toBe(false);
  });

  it('gives a paragraph that moved within its clause two rows: cut here, added there', () => {
    const doc: LegalInsightsDoc = {
      blocks: [
        { index: 0, kind: 'heading', page: 1, spans: [{ op: 'equal', text: '1. Notices' }] },
        { index: 1, kind: 'paragraph', page: 1, spans: [{ op: 'move_from', text: 'Notices are in English.', stopId: 1 }] },
        { index: 2, kind: 'paragraph', page: 1, spans: [{ op: 'equal', text: 'Notices are in writing.' }] },
        { index: 3, kind: 'paragraph', page: 1, spans: [{ op: 'move_to', text: 'Notices are in English.', stopId: 2 }] },
      ],
    };
    expect(buildIssuesList(doc, analyzeLegalInsights(doc)).rows.map((row) => [row.originalText, row.modifiedText])).toEqual([['Notices are in English.', ''], ['', 'Notices are in English.']]);
  });

  it.each([
    ['converts into 1.5 Shares', 'converts into 15 Shares', false],
    ['1,000 Shares', '1.000 Shares', false],
    ['in 2 or 3 classes', 'in 23 classes', false],
    ['1.5 Shares, fully paid', '1.5 shares; fully paid', true],
  ])('a changed number is never a change of punctuation: "%s" to "%s"', (before, after, minor) => {
    const doc: LegalInsightsDoc = { blocks: [{ index: 0, kind: 'paragraph', page: 1, spans: [{ op: 'delete', text: before, stopId: 1 }, { op: 'insert', text: after, stopId: 2 }] }] };
    const list = buildIssuesList(doc, analyzeLegalInsights(doc), { filter: 'material' });
    expect([list.rows.length, list.skippedMinorRows]).toEqual(minor ? [0, 1] : [1, 0]);
  });
});
