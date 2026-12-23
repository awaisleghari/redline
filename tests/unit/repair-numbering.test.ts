/**
 * Regression tests for cross-document automatic numbering remapping in Producer
 * (`repairParagraphProperties` + `produceTrackedChanges`).
 *
 * When original and modified Word documents come from different templates that
 * reuse the same `w:numId` for different list definitions, docxodus remaps
 * modified's list to a new `w:numId` in the merged `word/numbering.xml`.
 * `repairParagraphProperties` must map modified's `numId` values into the
 * tracked document's namespace instead of blindly overwriting them back to
 * original's colliding IDs.
 */
import { Document, Packer, Paragraph } from 'docx';
import { initialize } from 'docxodus/core';
import { describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { repairParagraphProperties } from '../../src/producer/repair-paragraphs';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const wrapDoc = (bodyXml: string): string =>
  `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body>${bodyXml}</w:body></w:document>`;

const wrapNumbering = (bodyXml: string): string =>
  `<?xml version="1.0" encoding="UTF-8"?><w:numbering xmlns:w="${W_NS}">${bodyXml}</w:numbering>`;

const makeNumberedDoc = async (
  configs: Array<{ reference: string; format: 'decimal' | 'lowerLetter' | 'lowerRoman'; text: string }>,
  items: Array<{ text: string; reference: string; level?: number }>,
): Promise<Uint8Array> => {
  const doc = new Document({
    numbering: {
      config: configs.map((c) => ({
        reference: c.reference,
        levels: [{ level: 0, format: c.format, text: c.text, alignment: 'left' }],
      })),
    },
    sections: [
      {
        children: items.map(
          (item) =>
            new Paragraph({
              text: item.text,
              numbering: { reference: item.reference, level: item.level ?? 0 },
            }),
        ),
      },
    ],
  });
  return new Uint8Array(await Packer.toBuffer(doc));
};

describe('repairParagraphProperties cross-document numId remapping', () => {
  it('remaps modified numId to tracked numId when original and modified collide on numId=2', () => {
    const modifiedNumberingXml = wrapNumbering(`
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
    `);

    const trackedNumberingXml = wrapNumbering(`
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%1)"/></w:lvl>
      </w:abstractNum>
      <w:abstractNum w:abstractNumId="2">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
      <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
    `);

    const modifiedDoc = wrapDoc(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>First resolution</w:t></w:r></w:p>
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>Second resolution</w:t></w:r></w:p>
    `);

    // Engine already remapped survivor 1 to numId="3" and dropped numbering on survivor 2.
    const trackedDoc = wrapDoc(`
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr><w:rPr><w:del/></w:rPr></w:pPr><w:del><w:r><w:delText>Form 17 item A</w:delText></w:r></w:del></w:p>
      <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr><w:r><w:t>First resolution</w:t></w:r></w:p>
      <w:p><w:r><w:t>Second resolution</w:t></w:r></w:p>
    `);

    const repaired = repairParagraphProperties(trackedDoc, modifiedDoc, {
      trackedNumberingXml,
      modifiedNumberingXml,
    });
    expect(repaired).toBeDefined();
    const numIds = repaired!.match(/w:numId w:val="\d+"/g);
    // Deleted original keeps numId="2", BOTH surviving paragraphs carry remapped numId="3".
    expect(numIds).toEqual(['w:numId w:val="2"', 'w:numId w:val="3"', 'w:numId w:val="3"']);
  });

  it('passes both tracked and static Checker when colliding templates both use numId=2', async () => {
    await initialize();
    const original = await makeNumberedDoc(
      [{ reference: 'orig-list', format: 'lowerLetter', text: '(%1)' }],
      [
        { text: 'Form 17 item A', reference: 'orig-list' },
        { text: 'Form 17 item B', reference: 'orig-list' },
      ],
    );
    const modified = await makeNumberedDoc(
      [{ reference: 'mod-list', format: 'decimal', text: '%1.' }],
      [
        { text: 'First resolution', reference: 'mod-list' },
        { text: 'Second resolution', reference: 'mod-list' },
      ],
    );

    const tracked = await produceTrackedChanges(original, modified);
    const trackedReport = await checkTrackedChanges({ original, modified, output: tracked });
    expect(trackedReport.checks.filter((c) => !c.passed)).toEqual([]);
    expect(trackedReport.passed).toBe(true);

    const details = { originalName: 'orig.docx', modifiedName: 'mod.docx', comparedAt: '23 December 2026 at 01:17 (UTC+00:00)' };
    const staticResult = await makeStaticRedline(tracked, original, details);
    const staticReport = await checkStaticRedline({
      original,
      modified,
      output: staticResult.docx,
      ...details,
    });
    expect(staticReport.checks.filter((c) => !c.passed)).toEqual([]);
    expect(staticReport.passed).toBe(true);
  });

  it('passes both tracked and static Checker with multiple restarted identical-format lists', async () => {
    await initialize();
    const original = await makeNumberedDoc(
      [
        { reference: 'o1', format: 'lowerLetter', text: '(%1)' },
        { reference: 'o2', format: 'lowerRoman', text: '%1)' },
      ],
      [
        { text: 'Original alpha item', reference: 'o1' },
        { text: 'Original roman item', reference: 'o2' },
      ],
    );
    const modified = await makeNumberedDoc(
      [
        { reference: 'm1', format: 'decimal', text: '%1.' },
        { reference: 'm2', format: 'decimal', text: '%1.' },
      ],
      [
        { text: 'Part A clause one', reference: 'm1' },
        { text: 'Part A clause two', reference: 'm1' },
        { text: 'Part B clause one', reference: 'm2' },
      ],
    );

    const tracked = await produceTrackedChanges(original, modified);
    const trackedReport = await checkTrackedChanges({ original, modified, output: tracked });
    expect(trackedReport.checks.filter((c) => !c.passed)).toEqual([]);
    expect(trackedReport.passed).toBe(true);

    const details = { originalName: 'orig.docx', modifiedName: 'mod.docx', comparedAt: '23 December 2026 at 01:17 (UTC+00:00)' };
    const staticResult = await makeStaticRedline(tracked, original, details);
    const staticReport = await checkStaticRedline({
      original,
      modified,
      output: staticResult.docx,
      ...details,
    });
    expect(staticReport.checks.filter((c) => !c.passed)).toEqual([]);
    expect(staticReport.passed).toBe(true);
  });
});
