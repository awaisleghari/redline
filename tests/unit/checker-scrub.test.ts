import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { runScrubDocx } from '../../src/app/scrub-flow';
import { checkScrubbedDocx } from '../../src/checker';
import { scrubDocx } from '../../src/producer/scrub-docx';
import { buildDirtyDocx } from '../fixtures/dirty-docx';

describe('checkScrubbedDocx (Independent Checker gate)', () => {
  it('passes scrubbed dirty DOCX for both removeHiddenText=false and removeHiddenText=true', async () => {
    const dirty = await buildDirtyDocx();

    for (const removeHiddenText of [false, true]) {
      const { docx } = await scrubDocx(dirty, { removeHiddenText });
      const report = await checkScrubbedDocx({
        originalDocx: dirty,
        scrubbedDocx: docx,
        removeHiddenText,
      });

      expect(report.output).toBe('scrubbed-docx');
      expect(report.passed).toBe(true);
      expect(report.checks).toHaveLength(3);
      expect(report.checks.every((c) => c.passed)).toBe(true);
    }
  });

  it('catches dropped or altered visible text/figures (fails scrub-content-intact)', async () => {
    const dirty = await buildDirtyDocx();
    const { docx } = await scrubDocx(dirty);
    const z = await JSZip.loadAsync(docx);
    const xml = await z.file('word/document.xml')!.async('string');
    z.file('word/document.xml', xml.replace('$500,000', '$50,000'));

    const report = await checkScrubbedDocx({
      originalDocx: dirty,
      scrubbedDocx: await z.generateAsync({ type: 'uint8array' }),
    });
    expect(report.passed).toBe(false);
    expect(report.checks.find((c) => c.id === 'scrub-content-intact')?.passed).toBe(false);
  });

  it('catches altered visible formatting (fails scrub-content-intact)', async () => {
    const dirty = await buildDirtyDocx();
    const { docx } = await scrubDocx(dirty);
    const z = await JSZip.loadAsync(docx);
    const xml = await z.file('word/document.xml')!.async('string');
    const stripped = xml.replace(/<w:b\/>|<w:b\s+w:val="(?:1|true|on)"\/>/, '');
    expect(stripped).not.toBe(xml);
    z.file('word/document.xml', stripped);

    const report = await checkScrubbedDocx({
      originalDocx: dirty,
      scrubbedDocx: await z.generateAsync({ type: 'uint8array' }),
    });
    expect(report.passed).toBe(false);
    expect(report.checks.find((c) => c.id === 'scrub-content-intact')?.passed).toBe(false);
  });

  it('catches leftover comment anchor, tracked change, trackRevisions, core/app metadata, custom.xml, thumbnail, RSIDs, unbound customXml, and leftover vanish', async () => {
    const dirty = await buildDirtyDocx();
    const { docx } = await scrubDocx(dirty, { removeHiddenText: true });

    const mutateXml = async (part: string, fn: (xml: string) => string): Promise<Uint8Array> => {
      const z = await JSZip.loadAsync(docx);
      const xml = await z.file(part)!.async('string');
      const next = fn(xml);
      expect(next, `Mutation for ${part} must actually change XML`).not.toBe(xml);
      z.file(part, next);
      return z.generateAsync({ type: 'uint8array' });
    };

    const cases: { name: string; build: () => Promise<Uint8Array>; removeHiddenText?: boolean }[] = [
      { name: 'commentRangeStart', build: () => mutateXml('word/document.xml', (x) => x.replace('</w:body>', '<w:p><w:commentRangeStart w:id="0"/></w:p></w:body>')) },
      { name: 'leftover w:ins', build: () => mutateXml('word/document.xml', (x) => x.replace('</w:body>', '<w:p><w:ins w:id="9" w:author="X"><w:r><w:t>X</w:t></w:r></w:ins></w:p></w:body>')) },
      { name: 'trackRevisions', build: () => mutateXml('word/settings.xml', (x) => x.replace('</w:settings>', '<w:trackRevisions/></w:settings>')) },
      { name: 'rsids in settings', build: () => mutateXml('word/settings.xml', (x) => x.replace('</w:settings>', '<w:rsids><w:rsid w:val="00AA11BB"/></w:rsids></w:settings>')) },
      { name: 'w:rsidR attribute', build: () => mutateXml('word/document.xml', (x) => x.replace('<w:p>', '<w:p w:rsidR="00AA11BB">')) },
      {
        name: 'dc:creator',
        build: () =>
          mutateXml('docProps/core.xml', (x) =>
            x.includes('</cp:coreProperties>')
              ? x.replace('</cp:coreProperties>', '<dc:creator>Leak</dc:creator></cp:coreProperties>')
              : x.replace(/\/>$/, '><dc:creator>Leak</dc:creator></cp:coreProperties>'),
          ),
      },
      {
        name: 'Company in app.xml',
        build: () =>
          mutateXml('docProps/app.xml', (x) =>
            x.includes('</Properties>')
              ? x.replace('</Properties>', '<Company>Secret Firm</Company></Properties>')
              : x.replace(/\/>$/, '><Company>Secret Firm</Company></Properties>'),
          ),
      },
      {
        name: 'leftover custom.xml',
        build: async () => {
          const z = await JSZip.loadAsync(docx);
          z.file('docProps/custom.xml', '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"/>');
          return z.generateAsync({ type: 'uint8array' });
        },
      },
      {
        name: 'leftover thumbnail',
        build: async () => {
          const z = await JSZip.loadAsync(docx);
          z.file('docProps/thumbnail.jpeg', new Uint8Array([0xff, 0xd8, 0xff, 0xd9]));
          return z.generateAsync({ type: 'uint8array' });
        },
      },
      {
        name: 'leftover unbound customXml',
        build: async () => {
          const z = await JSZip.loadAsync(docx);
          z.file('customXml/item9.xml', '<secret/>');
          return z.generateAsync({ type: 'uint8array' });
        },
      },
      {
        name: 'leftover w:vanish text when removeHiddenText=true',
        removeHiddenText: true,
        build: () => mutateXml('word/document.xml', (x) => x.replace('</w:body>', '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>LEAK</w:t></w:r></w:p></w:body>')),
      },
    ];

    for (const tc of cases) {
      const report = await checkScrubbedDocx({
        originalDocx: dirty,
        scrubbedDocx: await tc.build(),
        removeHiddenText: tc.removeHiddenText ?? true,
      });
      expect(report.passed, `Expected sabotage "${tc.name}" to fail`).toBe(false);
      expect(report.checks.find((c) => c.id === 'scrub-metadata-clean')?.passed, `Expected scrub-metadata-clean to fail for "${tc.name}"`).toBe(false);
    }
  });

  it('catches broken relationship / dangling content-type override (fails scrub-structure)', async () => {
    const dirty = await buildDirtyDocx();
    const { docx } = await scrubDocx(dirty);
    const z = await JSZip.loadAsync(docx);
    const ct = await z.file('[Content_Types].xml')!.async('string');
    z.file('[Content_Types].xml', ct.replace('</Types>', '<Override PartName="/word/missing.xml" ContentType="application/xml"/></Types>'));

    const report = await checkScrubbedDocx({
      originalDocx: dirty,
      scrubbedDocx: await z.generateAsync({ type: 'uint8array' }),
    });
    expect(report.passed).toBe(false);
    expect(report.checks.find((c) => c.id === 'scrub-structure')?.passed).toBe(false);
  });

  it('runScrubDocx releases bytes only when Checker passes all 3 checks and withholds on failure', async () => {
    const dirty = await buildDirtyDocx();

    const ok = await runScrubDocx(
      { originalDocx: dirty, removeHiddenText: true },
      { scrubDocx, checkScrubbedDocx },
    );
    expect(ok.checkReport.passed).toBe(true);
    expect(ok.docx).toBeDefined();
    expect(ok.scrubReport.commentsRemoved).toBe(2);

    const blockedWrongOutput = await runScrubDocx(
      { originalDocx: dirty },
      {
        scrubDocx,
        checkScrubbedDocx: async () => ({
          output: 'static-redline',
          passed: true,
          checks: [
            { id: 'scrub-content-intact', title: 'a', passed: true },
            { id: 'scrub-metadata-clean', title: 'b', passed: true },
            { id: 'scrub-structure', title: 'c', passed: true },
          ],
        }),
      },
    );
    expect(blockedWrongOutput.docx).toBeUndefined();

    const blockedExtraCheck = await runScrubDocx(
      { originalDocx: dirty },
      {
        scrubDocx,
        checkScrubbedDocx: async () => ({
          output: 'scrubbed-docx',
          passed: true,
          checks: [
            { id: 'scrub-content-intact', title: 'a', passed: true },
            { id: 'scrub-metadata-clean', title: 'b', passed: true },
            { id: 'scrub-structure', title: 'c', passed: true },
            { id: 'scrub-structure', title: 'dup', passed: false },
          ],
        }),
      },
    );
    expect(blockedExtraCheck.docx).toBeUndefined();
  });

  it('passes removeHiddenText=true on a document containing visible hyperlinks and hidden runs with tab markers', async () => {
    const dirty = await buildDirtyDocx();
    const z = await JSZip.loadAsync(dirty);
    const docXml = await z.file('word/document.xml')!.async('string');
    const extra =
      `<w:p><w:hyperlink r:id="rIdExtLink"><w:r><w:t>Example Link</w:t></w:r></w:hyperlink></w:p>` +
      `<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>DROP ME</w:t><w:tab/></w:r><w:r><w:t>After tab</w:t></w:r></w:p>`;
    const withNs = docXml.includes('xmlns:r=')
      ? docXml
      : docXml.replace('<w:document ', '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
    z.file('word/document.xml', withNs.replace(/<w:sectPr\b/, `${extra}<w:sectPr`));

    const rels = await z.file('word/_rels/document.xml.rels')!.async('string');
    z.file(
      'word/_rels/document.xml.rels',
      rels.replace(
        '</Relationships>',
        `<Relationship Id="rIdExtLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>`,
      ),
    );
    const input = await z.generateAsync({ type: 'uint8array' });
    const { docx } = await scrubDocx(input, { removeHiddenText: true });
    const report = await checkScrubbedDocx({ originalDocx: input, scrubbedDocx: docx, removeHiddenText: true });
    expect(report.passed, JSON.stringify(report.checks)).toBe(true);
  });

  it('catches Strict OOXML tracked changes and vanish in a secondary word part, non-default docProps paths, nested customXml, and w:val=FALSE handling', async () => {
    const dirty = await buildDirtyDocx();
    const { docx } = await scrubDocx(dirty, { removeHiddenText: true });

    // Strict OOXML tracked change in secondary part
    {
      const z = await JSZip.loadAsync(docx);
      z.file(
        'word/header_leak.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<w:hdr xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main">` +
          `<w:p><w:ins w:id="1" w:author="Leak"><w:r><w:t>X</w:t></w:r></w:ins></w:p></w:hdr>`,
      );
      const report = await checkScrubbedDocx({
        originalDocx: dirty,
        scrubbedDocx: await z.generateAsync({ type: 'uint8array' }),
        removeHiddenText: true,
      });
      expect(report.checks.find((c) => c.id === 'scrub-metadata-clean')?.passed).toBe(false);
    }

    // Strict OOXML vanish in secondary part
    {
      const z = await JSZip.loadAsync(docx);
      z.file(
        'word/vanish_leak.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<w:hdr xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main">` +
          `<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>SECRET</w:t></w:r></w:p></w:hdr>`,
      );
      const report = await checkScrubbedDocx({
        originalDocx: dirty,
        scrubbedDocx: await z.generateAsync({ type: 'uint8array' }),
        removeHiddenText: true,
      });
      expect(report.checks.find((c) => c.id === 'scrub-metadata-clean')?.passed).toBe(false);
    }

    // Nested customXml store
    {
      const z = await JSZip.loadAsync(docx);
      z.file('customXml/sub/item1.xml', '<secret/>');
      const report = await checkScrubbedDocx({
        originalDocx: dirty,
        scrubbedDocx: await z.generateAsync({ type: 'uint8array' }),
        removeHiddenText: true,
      });
      expect(report.checks.find((c) => c.id === 'scrub-metadata-clean')?.passed).toBe(false);
    }

    // Non-default custom-properties path wired via _rels/.rels
    {
      const z = await JSZip.loadAsync(dirty);
      z.file(
        'meta/custom2.xml',
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" ` +
          `xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">` +
          `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Matter"><vt:lpwstr>SECRET</vt:lpwstr></property></Properties>`,
      );
      const rootRels = await z.file('_rels/.rels')!.async('string');
      z.file(
        '_rels/.rels',
        rootRels.replace(
          '</Relationships>',
          `<Relationship Id="rIdCustom2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="meta/custom2.xml"/></Relationships>`,
        ),
      );
      const ct = await z.file('[Content_Types].xml')!.async('string');
      z.file(
        '[Content_Types].xml',
        ct.replace('</Types>', `<Override PartName="/meta/custom2.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>`),
      );
      const input = await z.generateAsync({ type: 'uint8array' });
      const scrubbed = await scrubDocx(input, { removeHiddenText: true });
      const scrubbedZip = await JSZip.loadAsync(scrubbed.docx);
      expect(scrubbedZip.file('meta/custom2.xml')).toBeNull();
      const report = await checkScrubbedDocx({ originalDocx: input, scrubbedDocx: scrubbed.docx, removeHiddenText: true });
      expect(report.passed, JSON.stringify(report.checks)).toBe(true);
    }

    // Case-insensitive w:vanish w:val="FALSE" override kept & passes Checker
    {
      const z = await JSZip.loadAsync(dirty);
      const docXml = await z.file('word/document.xml')!.async('string');
      z.file('word/document.xml', docXml.replace('w:val="0"', 'w:val="FALSE"'));
      const input = await z.generateAsync({ type: 'uint8array' });
      const scrubbed = await scrubDocx(input, { removeHiddenText: true });
      const report = await checkScrubbedDocx({ originalDocx: input, scrubbedDocx: scrubbed.docx, removeHiddenText: true });
      expect(report.passed, JSON.stringify(report.checks)).toBe(true);
    }
  });
});
