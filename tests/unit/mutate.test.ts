/**
 * Tests for corpus mutator expansion (Batch B6e):
 * Verifies mutations inside hyperlinks, footnotes (with separator skipping & footnoteRef), merged table cells
 * (gridSpan / vMerge restart), and dual-form mc:AlternateContent text boxes, AND verifies mutated documents
 * pass both Checker checks cleanly.
 */
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { mutate } from '../../scripts/corpus/mutate';
import { buildPair, pairById } from '../fixtures/pairs';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '08 December 2026 at 12:00 UTC' };
const decoder = new TextDecoder();
const encoder = new TextEncoder();

beforeAll(async () => {
  await initialize();
});

describe('corpus mutator handles hyperlinks, footnotes, merged cells, and dual-form text boxes (B6e)', () => {
  it('mutates all four structures safely and passes both Checker gates', async () => {
    const base = (await buildPair(pairById('footnote-change'))).original;
    const files = await unzip(base);

    const NS_BOX = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"';
    const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const boxBody = '<w:txbxContent><w:p><w:r><w:t xml:space="preserve">Box warranty notice applies strictly to deliverables under schedule one.</w:t></w:r></w:p></w:txbxContent>';
    const extraBlocks =
      `<w:p><w:r><w:t xml:space="preserve">Refer to </w:t></w:r><w:hyperlink r:id="rIdMutLink"><w:r><w:t xml:space="preserve">the Supplier standard terms and schedule definitions</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> for details.</w:t></w:r></w:p>` +
      `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Horizontal merged header schedule obligations and material terms.</w:t></w:r></w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Vertical merged cell liability notice and supplier covenant.</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Ordinary cell one.</w:t></w:r></w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Ordinary cell two.</w:t></w:r></w:p></w:tc></w:tr>` +
      `</w:tbl>` +
      `<w:p><w:r><mc:AlternateContent ${NS_BOX}><mc:Choice Requires="wps"><w:drawing><wps:txbx>${boxBody}</wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox>${boxBody}</v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;

    files.set('word/document.xml', encoder.encode(decoder.decode(files.get('word/document.xml')!).replace('</w:body>', `${extraBlocks}</w:body>`)));
    files.set(
      'word/_rels/document.xml.rels',
      encoder.encode(
        decoder
          .decode(files.get('word/_rels/document.xml.rels')!)
          .replace('</Relationships>', `<Relationship Id="rIdMutLink" Type="${REL}/hyperlink" Target="https://example.com/terms" TargetMode="External"/></Relationships>`),
      ),
    );
    // Ensure footnotes.xml has both a separator note (must NOT be corrupted) and a real footnote with <w:footnoteRef/>.
    const fnXml = decoder.decode(files.get('word/footnotes.xml')!);
    const richFn =
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Footnote clarity notice regarding reasonable notice and indemnification.</w:t></w:r></w:p></w:footnote>';
    files.set('word/footnotes.xml', encoder.encode(fnXml.replace(/<w:footnote\b.*<\/w:footnote>/s, richFn)));

    const richDocx = await zip(files);
    const mutation = await mutate(richDocx, 42, 60);

    expect(mutation.tally['hyperlink edited'] ?? 0).toBeGreaterThan(0);
    expect(mutation.tally['merged cell edited'] ?? 0).toBeGreaterThan(0);
    expect(mutation.tally['text box edited'] ?? 0).toBeGreaterThan(0);
    expect(mutation.tally['footnote edited'] ?? 0).toBeGreaterThan(0);

    // Dual-form text box Choice and Fallback must hold identical text after mutation.
    const outFiles = await unzip(mutation.docx);
    const outDoc = decoder.decode(outFiles.get('word/document.xml')!);
    const choiceText = /<mc:Choice[^>]*>.*?<w:txbxContent>(.*?)<\/w:txbxContent>/s.exec(outDoc)![1];
    const fallbackText = /<mc:Fallback>.*?<w:txbxContent>(.*?)<\/w:txbxContent>/s.exec(outDoc)![1];
    expect(choiceText).toBe(fallbackText);

    // Output passes full Producer + Checker pipeline.
    const tracked = await produceTrackedChanges(richDocx, mutation.docx);
    expect((await checkTrackedChanges({ original: richDocx, modified: mutation.docx, output: tracked })).checks.filter((c) => !c.passed)).toEqual([]);
    const staticOut = await makeStaticRedline(tracked, richDocx, COVER);
    expect((await checkStaticRedline({ original: richDocx, modified: mutation.docx, output: staticOut.docx, ...COVER })).checks.filter((c) => !c.passed)).toEqual([]);
  });
});
