/**
 * TDD regression tests for mixed `<w:fldChar>` / `<w:instrText>` + `<w:t>` runs inside a single `<w:r>`.
 */
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { splitMixedFieldRuns, splitMixedFieldRunsInPart } from '../../src/producer/split-field-runs';
import { buildDocx } from '../fixtures/pairs';

const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const COVER = {
  originalName: 'original.docx',
  modifiedName: 'modified.docx',
  comparedAt: '16 December 2026 at 05:00 (UTC+00:00)',
};
const decoder = new TextDecoder();
const encoder = new TextEncoder();

beforeAll(async () => {
  await initialize();
});

async function withParagraphXml(paragraphXml: string): Promise<Uint8Array> {
  const base = await buildDocx({ blocks: [{ kind: 'p', text: 'placeholder' }] });
  const files = await unzip(base);
  const docXml = decoder.decode(files.get('word/document.xml')!);
  const replaced = docXml.replace(/<w:body>[\s\S]*?<w:sectPr/, `<w:body>${paragraphXml}<w:sectPr`);
  files.set('word/document.xml', encoder.encode(replaced));
  return zip(files);
}

describe('splitMixedFieldRuns', () => {
  it('splits mixed field and text children into sibling <w:r> runs keeping <w:rPr> and attributes', () => {
    const xml =
      `<w:document ${W_NS}><w:body><w:p>` +
      `<w:r w:rsidR="00AB1234"><w:rPr><w:b/></w:rPr>` +
      `<w:t xml:space="preserve">See Section </w:t>` +
      `<w:fldChar w:fldCharType="begin"/>` +
      `<w:instrText xml:space="preserve"> REF _Ref_setoff \\w \\h </w:instrText>` +
      `<w:fldChar w:fldCharType="separate"/>` +
      `<w:t>5.5</w:t>` +
      `<w:fldChar w:fldCharType="end"/>` +
      `<w:t xml:space="preserve"> of the Agreement.</w:t>` +
      `</w:r>` +
      `</w:p></w:body></w:document>`;

    const split = splitMixedFieldRunsInPart(xml);
    expect(split).toBeDefined();
    expect(split!.match(/<w:r\b/g)?.length).toBe(7);
    expect(split!.match(/<w:rPr>/g)?.length).toBe(7);
    expect(split!.match(/w:rsidR="00AB1234"/g)?.length).toBe(7);
    expect(split).toContain('<w:fldChar w:fldCharType="begin"/>');
    expect(split).toContain('<w:instrText xml:space="preserve"> REF _Ref_setoff \\w \\h </w:instrText>');
    expect(split).toContain('<w:t>5.5</w:t>');
    expect(split).toContain('<w:t xml:space="preserve"> of the Agreement.</w:t>');
  });

  it('leaves normal single-child or non-field runs untouched', () => {
    const clean =
      `<w:document ${W_NS}><w:body><w:p>` +
      `<w:r><w:rPr><w:b/></w:rPr><w:t>Plain text</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `</w:p></w:body></w:document>`;
    expect(splitMixedFieldRunsInPart(clean)).toBeUndefined();
  });

  it('allows full Word-vs-Word comparison to pass all Checker checks on mixed field+text runs', async () => {
    const makeMixedPara = (days: string): string =>
      `<w:p><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">Reconciliation</w:t></w:r>` +
      `<w:r><w:t xml:space="preserve">. As of the close of each Business Day, or such other period as the Operating Procedures specify, Party B shall prepare and deliver to Party A a reconciliation of the amounts due after set-off under Section </w:t>` +
      `<w:fldChar w:fldCharType="begin"/>` +
      `<w:instrText xml:space="preserve"> REF _Ref_setoff \\w \\h </w:instrText>` +
      `<w:fldChar w:fldCharType="separate"/>` +
      `<w:t>5.5</w:t>` +
      `<w:fldChar w:fldCharType="end"/>` +
      `<w:t xml:space="preserve"> of the Agreement. The Party owing that net amount shall pay it within ${days} after delivery of the reconciliation.</w:t>` +
      `</w:r></w:p>`;

    const orig = await withParagraphXml(makeMixedPara('one Business Day'));
    const mod = await withParagraphXml(makeMixedPara('two Business Days'));

    const untouched = await splitMixedFieldRuns(
      await buildDocx({ blocks: [{ kind: 'p', text: 'No field runs here.' }] }),
    );
    expect(untouched).toBeInstanceOf(Uint8Array);

    const tracked = await produceTrackedChanges(orig, mod);
    const trackedReport = await checkTrackedChanges({ original: orig, modified: mod, output: tracked });
    expect(trackedReport.checks.filter((c) => !c.passed)).toEqual([]);
    expect(trackedReport.passed).toBe(true);

    const made = await makeStaticRedline(tracked, orig, COVER);
    const staticReport = await checkStaticRedline({
      original: orig,
      modified: mod,
      output: made.docx,
      ...COVER,
    });
    expect(staticReport.checks.filter((c) => !c.passed)).toEqual([]);
    expect(staticReport.passed).toBe(true);
  });
});
