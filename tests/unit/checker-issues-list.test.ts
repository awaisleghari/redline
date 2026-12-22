import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import { compareDocuments, initialize } from 'docxodus/core';
import JSZip from 'jszip';
import { beforeAll, describe, expect, it } from 'vitest';
import { runIssuesListExport } from '../../src/app/issues-list-flow';
import { checkIssuesList } from '../../src/checker';
import {
  analyzeLegalInsights,
  buildIssuesList,
  buildIssuesListCsvBytes,
  buildIssuesListDocx,
  fromPdfCompareOutput,
  fromStaticRedlineDocx,
} from '../../src/producer/legal-intel';
import { buildStaticRedlineDocx } from '../../src/producer/local-exporters';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import type { PdfCompareOutput } from '../../src/producer/pdf-protocol';
import { REVISION_AUTHOR } from '../../src/producer/protocol';

beforeAll(async () => {
  await initialize();
});

async function makeRealWordPair() {
  const build = async (isMod: boolean): Promise<Uint8Array> => {
    const doc = new Document({
      sections: [
        {
          children: [
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Section 1.1 Liability')] }),
            new Paragraph({
              children: [
                new TextRun(
                  isMod
                    ? 'Total liability shall not exceed $500,000 and payment is due in 15 Business Days.'
                    : 'Total liability shall not exceed $300,000 and payment is due in 30 days.',
                ),
              ],
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Section 2.1 Notices')] }),
            new Paragraph({
              children: [
                new TextRun(isMod ? 'Notices shall be sent by email; promptly.' : 'Notices shall be sent by email, promptly.'),
              ],
            }),
          ],
        },
      ],
    });
    return new Uint8Array(await Packer.toBuffer(doc));
  };

  const orig = await build(false);
  const mod = await build(true);
  const tracked = await compareDocuments(orig, mod, { authorName: REVISION_AUTHOR });
  const { docx: staticDocx } = await makeStaticRedline(tracked, orig, {
    originalName: 'MSA v1.docx',
    modifiedName: 'MSA v2.docx',
    comparedAt: '21 December 2026 at 18:30 (UTC-05:00)',
  });
  return { staticDocx, originalName: 'MSA v1.docx', modifiedName: 'MSA v2.docx', comparedAt: '21 December 2026 at 18:30 (UTC-05:00)' };
}

describe('checkIssuesList (Independent Checker gate)', () => {
  it('passes real Word <-> Word comparison for both DOCX and CSV (all and material filters)', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt, pairKind: 'docx-docx' },
    });
    const report = analyzeLegalInsights(insightsDoc);

    for (const filter of ['all', 'material'] as const) {
      const summary = buildIssuesList(insightsDoc, report, { filter, meta: insightsDoc.meta });
      const docx = await buildIssuesListDocx(summary);
      const csv = buildIssuesListCsvBytes(summary);

      const check = await checkIssuesList({
        staticRedlineDocx: pair.staticDocx,
        originalName: pair.originalName,
        modifiedName: pair.modifiedName,
        issuesListDocx: docx,
        issuesListCsv: csv,
      });

      expect(check.output).toBe('issues-list');
      expect(check.passed).toBe(true);
      expect(check.checks.every((c) => c.passed)).toBe(true);
    }
  });

  it('passes Phase 1 PdfCompareOutput static redline DOCX and Issues List exports', async () => {
    const diff: PdfCompareOutput = {
      orig_tokens: 10,
      mod_tokens: 10,
      body_hunks: [],
      footnote_hunks: [],
      counts: { insertions: 1, deletions: 1, moves: 0 },
      page_map: [{ orig_page: 1, mod_page: 1, kind: 'matched' }],
      body_blocks: [
        {
          id: 1,
          kind: 'Heading',
          level: 1,
          stream: 'body',
          hunks: [{ op: 'equal', stream: 'body', text: '1. FEES', normalized: '1 fees', token_count: 2, orig_boxes: [], mod_boxes: [] }],
        },
        {
          id: 2,
          kind: 'Paragraph',
          stream: 'body',
          hunks: [
            { op: 'equal', stream: 'body', text: 'Fee is', normalized: 'fee is', token_count: 2, orig_boxes: [], mod_boxes: [] },
            { op: 'delete', stream: 'body', text: '$1,000', normalized: '$1,000', token_count: 1, orig_boxes: [], mod_boxes: [] },
            { op: 'insert', stream: 'body', text: '$2,500', normalized: '$2,500', token_count: 1, orig_boxes: [], mod_boxes: [] },
            { op: 'equal', stream: 'body', text: '.', normalized: '.', token_count: 1, orig_boxes: [], mod_boxes: [] },
          ],
        },
      ],
      footnote_blocks: [],
    };
    const meta = { originalName: 'old.pdf', modifiedName: 'new.pdf', comparedAt: '21 Dec 2026' };
    const staticDocx = await buildStaticRedlineDocx(diff, meta);
    const insightsDoc = fromPdfCompareOutput(diff, { meta: { ...meta, pairKind: 'pdf-pdf' } });
    const report = analyzeLegalInsights(insightsDoc);
    const summary = buildIssuesList(insightsDoc, report, { filter: 'all', meta: insightsDoc.meta });
    const docx = await buildIssuesListDocx(summary);
    const csv = buildIssuesListCsvBytes(summary);

    const check = await checkIssuesList({
      staticRedlineDocx: staticDocx,
      originalName: meta.originalName,
      modifiedName: meta.modifiedName,
      issuesListDocx: docx,
      issuesListCsv: csv,
    });
    expect(check.passed).toBe(true);
  });

  it('catches invented wording in DOCX table cell (fails issues-list-fidelity)', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta });
    const cleanDocx = await buildIssuesListDocx(summary);
    const z = await JSZip.loadAsync(cleanDocx);
    const xml = await z.file('word/document.xml')!.async('string');
    z.file('word/document.xml', xml.replace('$500,000', '$999,999,999 HALLUCINATED'));
    const tampered = await z.generateAsync({ type: 'uint8array' });

    const check = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListDocx: tampered,
    });
    expect(check.passed).toBe(false);
    expect(check.checks.find((c) => c.id === 'issues-list-fidelity')?.passed).toBe(false);
  });

  it('catches invented wording in CSV row (fails issues-list-fidelity)', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta });
    const cleanCsv = new TextDecoder().decode(buildIssuesListCsvBytes(summary));
    const tamperedCsv = new TextEncoder().encode(cleanCsv.replace('$500,000', '$888,888 FABRICATED'));

    const check = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListCsv: tamperedCsv,
    });
    expect(check.passed).toBe(false);
    expect(check.checks.find((c) => c.id === 'issues-list-fidelity')?.passed).toBe(false);
  });

  it('catches leftover <w:ins> tracked change in DOCX (fails issues-list-structure)', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta });
    const cleanDocx = await buildIssuesListDocx(summary);
    const z = await JSZip.loadAsync(cleanDocx);
    const xml = await z.file('word/document.xml')!.async('string');
    z.file(
      'word/document.xml',
      xml.replace('</w:body>', '<w:p><w:ins w:id="1" w:author="Sneaky"><w:r><w:t>Sneaky</w:t></w:r></w:ins></w:p></w:body>'),
    );
    const tampered = await z.generateAsync({ type: 'uint8array' });

    const check = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListDocx: tampered,
    });
    expect(check.passed).toBe(false);
    expect(check.checks.find((c) => c.id === 'issues-list-structure')?.passed).toBe(false);
  });

  it('catches row-count mismatch between DOCX and CSV (fails issues-list-fidelity)', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const report = analyzeLegalInsights(insightsDoc);
    const docx = await buildIssuesListDocx(buildIssuesList(insightsDoc, report, { filter: 'all', meta: insightsDoc.meta }));
    const csv = buildIssuesListCsvBytes(buildIssuesList(insightsDoc, report, { filter: 'material', meta: insightsDoc.meta }));

    const check = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListDocx: docx,
      issuesListCsv: csv,
    });
    expect(check.passed).toBe(false);
    expect(check.checks.find((c) => c.id === 'issues-list-fidelity')?.passed).toBe(false);
  });

  it('runIssuesListExport releases files only when Checker passes and withholds them on failure', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta });

    const ok = await runIssuesListExport(
      {
        staticRedlineDocx: pair.staticDocx,
        originalName: pair.originalName,
        modifiedName: pair.modifiedName,
        format: 'both',
        summary,
      },
      {
        buildDocx: buildIssuesListDocx,
        buildCsv: buildIssuesListCsvBytes,
        checkIssuesList,
      },
    );
    expect(ok.report.passed).toBe(true);
    expect(ok.docx).toBeDefined();
    expect(ok.csv).toBeDefined();

    const blocked = await runIssuesListExport(
      {
        staticRedlineDocx: pair.staticDocx,
        originalName: pair.originalName,
        modifiedName: pair.modifiedName,
        format: 'docx',
        summary,
      },
      {
        buildDocx: async () => {
          const z = await JSZip.loadAsync(await buildIssuesListDocx(summary));
          const xml = await z.file('word/document.xml')!.async('string');
          z.file('word/document.xml', xml.replace('$500,000', '$777,777 INVENTED'));
          return z.generateAsync({ type: 'uint8array' });
        },
        buildCsv: buildIssuesListCsvBytes,
        checkIssuesList,
      },
    );
    expect(blocked.report.passed).toBe(false);
    expect(blocked.docx).toBeUndefined();
    expect(blocked.csv).toBeUndefined();
  });

  it('catches hallucinated text wrapped inside w:hyperlink in column 3', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const cleanDocx = await buildIssuesListDocx(
      buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta }),
    );
    const z = await JSZip.loadAsync(cleanDocx);
    const xml = await z.file('word/document.xml')!.async('string');
    const injected = xml.replace(
      '$500,000</w:t></w:r>',
      '$500,000</w:t></w:r><w:hyperlink><w:r><w:t>$999,999 HALLUCINATED</w:t></w:r></w:hyperlink>',
    );
    expect(injected).not.toBe(xml);
    z.file('word/document.xml', injected);
    const check = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListDocx: await z.generateAsync({ type: 'uint8array' }),
    });
    expect(check.passed).toBe(false);
    expect(check.checks.find((c) => c.id === 'issues-list-fidelity')?.passed).toBe(false);
  });

  it('catches an extra fabricated table appended to w:body', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const cleanDocx = await buildIssuesListDocx(
      buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta }),
    );
    const z = await JSZip.loadAsync(cleanDocx);
    const xml = await z.file('word/document.xml')!.async('string');
    z.file('word/document.xml', xml.replace('</w:body>', '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Extra</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body>'));
    const check = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListDocx: await z.generateAsync({ type: 'uint8array' }),
    });
    expect(check.passed).toBe(false);
    expect(check.checks.find((c) => c.id === 'issues-list-structure')?.passed).toBe(false);
  });

  it('catches currency symbol and sign tampering ($500,000 -> €500,000 / -500,000)', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const cleanCsv = new TextDecoder().decode(
      buildIssuesListCsvBytes(
        buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta }),
      ),
    );
    for (const replacement of ['€500,000', '500,000%', "'-500,000"]) {
      const check = await checkIssuesList({
        staticRedlineDocx: pair.staticDocx,
        originalName: pair.originalName,
        modifiedName: pair.modifiedName,
        issuesListCsv: new TextEncoder().encode(cleanCsv.replace('$500,000', replacement)),
      });
      expect(check.passed).toBe(false);
      expect(check.checks.find((c) => c.id === 'issues-list-fidelity')?.passed).toBe(false);
    }
  });

  it('fails closed on blank filenames, swapped cover filenames, and deleted table', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const cleanDocx = await buildIssuesListDocx(
      buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta }),
    );

    const blankNames = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: '',
      modifiedName: '  ',
      issuesListDocx: cleanDocx,
    });
    expect(blankNames.passed).toBe(false);

    const swappedNames = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.modifiedName,
      modifiedName: pair.originalName,
      issuesListDocx: cleanDocx,
    });
    expect(swappedNames.passed).toBe(false);

    const z = await JSZip.loadAsync(cleanDocx);
    const xml = await z.file('word/document.xml')!.async('string');
    const withoutTbl = xml.replace(/<w:tbl>[\s\S]*<\/w:tbl>/, '');
    z.file('word/document.xml', withoutTbl);
    const deletedTbl = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListDocx: await z.generateAsync({ type: 'uint8array' }),
    });
    expect(deletedTbl.passed).toBe(false);
  });

  it('handles soft hyphens and zero-width characters consistently between Producer and Checker', async () => {
    const build = async (isMod: boolean): Promise<Uint8Array> => {
      const doc = new Document({
        sections: [
          {
            children: [
              new Paragraph({
                children: [
                  new TextRun(
                    isMod
                      ? 'The termin\u00ADation notice takes effect within 15 con\u200Btract days.'
                      : 'The termin\u00ADation notice takes effect within 30 con\u200Btract days.',
                  ),
                ],
              }),
            ],
          },
        ],
      });
      return new Uint8Array(await Packer.toBuffer(doc));
    };
    const orig = await build(false);
    const mod = await build(true);
    const tracked = await compareDocuments(orig, mod, { authorName: REVISION_AUTHOR });
    const { docx: staticDocx } = await makeStaticRedline(tracked, orig, {
      originalName: 'zh1.docx',
      modifiedName: 'zh2.docx',
      comparedAt: '22 Dec 2026',
    });
    const insightsDoc = await fromStaticRedlineDocx(staticDocx, {
      meta: { originalName: 'zh1.docx', modifiedName: 'zh2.docx', comparedAt: '22 Dec 2026' },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'all', meta: insightsDoc.meta });
    const check = await checkIssuesList({
      staticRedlineDocx: staticDocx,
      originalName: 'zh1.docx',
      modifiedName: 'zh2.docx',
      issuesListDocx: await buildIssuesListDocx(summary),
      issuesListCsv: buildIssuesListCsvBytes(summary),
    });
    expect(check.passed).toBe(true);
  });

  it('rejects un-neutralized CSV formulas, trailing chars after closing quotes, and extra checks in runIssuesListExport', async () => {
    const pair = await makeRealWordPair();
    const insightsDoc = await fromStaticRedlineDocx(pair.staticDocx, {
      meta: { originalName: pair.originalName, modifiedName: pair.modifiedName, comparedAt: pair.comparedAt },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta });
    const cleanCsv = new TextDecoder().decode(buildIssuesListCsvBytes(summary));

    const withFormula = cleanCsv.replace('Dollar Figure; Deadline / Time,', 'Dollar Figure; Deadline / Time,=1+1');
    expect(withFormula).not.toBe(cleanCsv);
    const formulaCheck = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListCsv: new TextEncoder().encode(withFormula),
    });
    expect(formulaCheck.passed).toBe(false);

    const withTrailingQuote = cleanCsv.replace('Item #,', '"Item #"EXTRA,');
    const quoteCheck = await checkIssuesList({
      staticRedlineDocx: pair.staticDocx,
      originalName: pair.originalName,
      modifiedName: pair.modifiedName,
      issuesListCsv: new TextEncoder().encode(withTrailingQuote),
    });
    expect(quoteCheck.passed).toBe(false);

    const extraCheckBlocked = await runIssuesListExport(
      {
        staticRedlineDocx: pair.staticDocx,
        originalName: pair.originalName,
        modifiedName: pair.modifiedName,
        format: 'csv',
        summary,
      },
      {
        buildDocx: buildIssuesListDocx,
        buildCsv: buildIssuesListCsvBytes,
        checkIssuesList: async () => ({
          output: 'issues-list',
          passed: true,
          checks: [
            { id: 'issues-list-structure', title: 's', passed: true },
            { id: 'issues-list-fidelity', title: 'f', passed: true },
            { id: 'issues-list-fidelity', title: 'dup', passed: false },
          ],
        }),
      },
    );
    expect(extraCheckBlocked.csv).toBeUndefined();
  });

  it('passes a genuine 0-row material Issues List export on a punctuation-only redline', async () => {
    const build = async (isMod: boolean): Promise<Uint8Array> => {
      const doc = new Document({
        sections: [
          {
            children: [
              new Paragraph({
                children: [new TextRun(isMod ? 'Notices shall be sent by email; promptly.' : 'Notices shall be sent by email, promptly.')],
              }),
            ],
          },
        ],
      });
      return new Uint8Array(await Packer.toBuffer(doc));
    };
    const orig = await build(false);
    const mod = await build(true);
    const tracked = await compareDocuments(orig, mod, { authorName: REVISION_AUTHOR });
    const { docx: staticDocx } = await makeStaticRedline(tracked, orig, {
      originalName: 'p1.docx',
      modifiedName: 'p2.docx',
      comparedAt: '22 Dec 2026',
    });
    const insightsDoc = await fromStaticRedlineDocx(staticDocx, {
      meta: { originalName: 'p1.docx', modifiedName: 'p2.docx', comparedAt: '22 Dec 2026' },
    });
    const summary = buildIssuesList(insightsDoc, analyzeLegalInsights(insightsDoc), { filter: 'material', meta: insightsDoc.meta });
    expect(summary.rows).toHaveLength(0);
    const check = await checkIssuesList({
      staticRedlineDocx: staticDocx,
      originalName: 'p1.docx',
      modifiedName: 'p2.docx',
      issuesListDocx: await buildIssuesListDocx(summary),
      issuesListCsv: buildIssuesListCsvBytes(summary),
    });
    expect(check.passed).toBe(true);
  });

  it('reads the redline as it is printed: a cross-reference beside a hyphen, and a symbol between two words', async () => {
    const pair = await makeRealWordPair();
    const z = await JSZip.loadAsync(pair.staticDocx);
    const xml = await z.file('word/document.xml')!.async('string');
    const field = (code: string, shows: string): string =>
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${shows}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const added = `<w:p>${field('REF secretbookmark', '1')}<w:r><w:t>-</w:t></w:r>${field('REF other', '6')}<w:r><w:t xml:space="preserve"> elects</w:t></w:r><w:r><w:sym w:font="Symbol" w:char="F05B"/></w:r><w:r><w:t>one at $ 75,000 and 5 % for 10 - 15 days</w:t></w:r></w:p>`;
    z.file('word/document.xml', xml.replace(/<w:sectPr(?![\s\S]*<w:sectPr)/, `${added}<w:sectPr`));
    const staticRedlineDocx = await z.generateAsync({ type: 'uint8array' });
    const csv = (words: string): Uint8Array =>
      buildIssuesListCsvBytes({ filter: 'all', totalRows: 1, materialRows: 1, skippedMinorRows: 0, rows: [{ itemNumber: 1, clauseLabel: '1', page: 1, endPage: 1, originalText: words, modifiedText: `${words} promptly`, spans: [], tags: ['Substantive Edit'], isMinor: false }] });
    const verdict = async (words: string) => (await checkIssuesList({ staticRedlineDocx, originalName: pair.originalName, modifiedName: pair.modifiedName, issuesListCsv: csv(words) })).passed;
    expect(await verdict('1-6 elects [one')).toBe(true);
    // A figure is the same figure a space away from its sign (as in the redline of a PDF); another sign is another figure.
    expect(await verdict('$75,000 at 5%')).toBe(true);
    expect(await verdict('€75,000 at 5%')).toBe(false);
    expect(await verdict('-75,000')).toBe(false);
    // A range is quoted as a range: its second number is no negative figure, and two numbers from elsewhere are no range.
    expect(await verdict('10-15 days')).toBe(true);
    expect(await verdict('10 - 15 days')).toBe(true);
    expect(await verdict('one -15 days')).toBe(false);
    expect(await verdict('one -6 days')).toBe(false);
    expect(await verdict('10-75,000 days')).toBe(false);
    // The code of a field is no word of the document.
    expect(await verdict('1-6 elects secretbookmark')).toBe(false);
  });
});
