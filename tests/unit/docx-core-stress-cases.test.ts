/**
 * Permanent regression suite for stress-test failure classes fixed in the Rust Word engine
 * (crates/redline-docx-core) and Producer helpers (src/producer/accept-changes.ts,
 * src/producer/static-redline.ts).
 *
 * Every fixture here is a clean, minimal, self-contained synthetic Word document.
 * Run: npx vitest run tests/unit/docx-core-stress-cases.test.ts
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import { acceptTrackedChanges, hasTrackedChanges } from '../../src/producer/accept-changes';
import initWasm, { compare_docx } from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { buildPair, pairById } from '../fixtures/pairs';

const COVER = {
  originalName: 'original.docx',
  modifiedName: 'modified.docx',
  comparedAt: '28 December 2026 at 08:00 (UTC+00:00)',
};
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const V = 'urn:schemas-microsoft-com:vml';
const O = 'urn:schemas-microsoft-com:office:office';
const HYPERLINK_REL = `${R}/hyperlink`;
const HEADER_REL = `${R}/header`;
const FOOTER_REL = `${R}/footer`;
const HEADER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml';
const FOOTER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml';
const FOOTNOTES_REL = `${R}/footnotes`;
const FOOTNOTES_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml';
const ENDNOTES_REL = `${R}/endnotes`;
const ENDNOTES_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml';

const decoder = new TextDecoder();
const encoder = new TextEncoder();
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

let base: Uint8Array;

beforeAll(async () => {
  base = (await buildPair(pairById('one-word-change'))).original;
  await initWasm({ module_or_path: readFileSync(join(process.cwd(), 'src/producer/docx-wasm/docx_compare_wasm_bg.wasm')) });
});

const p = (inner: string, pPr = ''): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const r = (text: string, rPr = ''): string => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const sect = (refs = ''): string =>
  `<w:sectPr>${refs}<w:pgSz w:w="11906" w:h="16838"/>` +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';
const hdrXml = (body: string): string => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W}" xmlns:r="${R}">${body}</w:hdr>`;
const ftrXml = (body: string): string => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W}" xmlns:r="${R}">${body}</w:ftr>`;
const notesXml = (tag: 'footnotes' | 'endnotes', inner: string): string =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} xmlns:w="${W}" xmlns:r="${R}">${inner}</w:${tag}>`;

interface Extras {
  files?: Record<string, string | Uint8Array>;
  relationships?: string;
  overrides?: string;
  styles?: string;
  numbering?: string;
  docAttrs?: string;
}

async function word(body: string, extras: Extras = {}): Promise<Uint8Array> {
  const files = await unzip(base);
  let xml = decoder.decode(files.get('word/document.xml')!);
  const tail = body.endsWith('</w:sectPr>') ? '' : sect();
  xml = xml.replace(/<w:body>[\s\S]*<\/w:body>/, () => `<w:body>${body}${tail}</w:body>`);
  for (const [prefix, uri] of [
    ['r', R],
    ['v', V],
    ['o', O],
  ] as const) {
    if (!xml.includes(`xmlns:${prefix}=`)) xml = xml.replace('<w:document ', `<w:document xmlns:${prefix}="${uri}" `);
  }
  if (extras.docAttrs) xml = xml.replace('<w:document ', `<w:document ${extras.docAttrs} `);
  files.set('word/document.xml', encoder.encode(xml));
  for (const [name, content] of Object.entries(extras.files ?? {})) {
    files.set(name, typeof content === 'string' ? encoder.encode(content) : content);
  }
  const amend = (name: string, fn: (s: string) => string): void => {
    const raw = files.get(name);
    if (raw) files.set(name, encoder.encode(fn(decoder.decode(raw))));
  };
  if (extras.styles) amend('word/styles.xml', (s) => s.replace('</w:styles>', `${extras.styles}</w:styles>`));
  if (extras.numbering) files.set('word/numbering.xml', encoder.encode(extras.numbering));
  if (extras.relationships) amend('word/_rels/document.xml.rels', (s) => s.replace('</Relationships>', `${extras.relationships}</Relationships>`));
  if (extras.overrides) amend('[Content_Types].xml', (s) => s.replace('</Types>', `${extras.overrides}</Types>`));
  return zip(files);
}

async function verifyBoth(original: Uint8Array, modified: Uint8Array): Promise<{ output: Uint8Array; files: Map<string, Uint8Array>; docXml: string; staticDocXml: string }> {
  const output = compare_docx(original, modified, JSON.stringify({ date: '2026-12-28T08:00:00Z' }));
  const files = await unzip(output);
  for (const [name, bytes] of files) {
    if (!/^word\/[^/]+\.xml$/.test(name)) continue;
    expect(() => {
      new DOMParser({
        onError: (level, msg) => {
          if (level !== 'warning') throw new Error(msg);
        },
      }).parseFromString(decoder.decode(bytes), 'application/xml');
    }, `${name} must be well-formed XML`).not.toThrow();
  }
  const origHad = await hasTrackedChanges(original);
  const modHad = await hasTrackedChanges(modified);
  const trackedChangesIn: 'both' | 'original' | 'modified' | undefined =
    origHad && modHad ? 'both' : origHad ? 'original' : modHad ? 'modified' : undefined;
  const coverOpts = trackedChangesIn ? { ...COVER, trackedChangesIn } : { ...COVER };

  const tc = await checkTrackedChanges({ original, modified, output });
  const tcFails = tc.checks.filter((k) => !k.passed).map((k) => `${k.failure?.message ?? 'failed'} (${k.failure?.where ?? ''})`);
  expect(tcFails, 'Tracked Changes Checker').toEqual([]);

  const made = await makeStaticRedline(output, original, coverOpts);
  const sr = await checkStaticRedline({ original, modified, output: made.docx, ...coverOpts });
  const srFails = sr.checks.filter((k) => !k.passed).map((k) => `${k.failure?.message ?? 'failed'} (${k.failure?.where ?? ''})`);
  expect(srFails, 'Static Redline Checker').toEqual([]);

  const staticFiles = await unzip(made.docx);
  return {
    output,
    files,
    docXml: decoder.decode(files.get('word/document.xml')!),
    staticDocXml: decoder.decode(staticFiles.get('word/document.xml')!),
  };
}

describe('Rust Word core stress-test regressions', () => {
  it('keeps nested w:hyperlink elements nested cleanly', async () => {
    const orig = await word(p(`<w:hyperlink w:anchor="_TocOuter">${r('1.3. ')}<w:hyperlink w:anchor="_TocInner">${r('Experience')}</w:hyperlink></w:hyperlink>`));
    const mod = await word(p(`<w:hyperlink w:anchor="_TocOuter">${r('1.3. ')}<w:hyperlink w:anchor="_TocInner">${r('Relevant Experience')}</w:hyperlink></w:hyperlink>`));
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).toMatch(/<w:hyperlink[^>]*w:anchor="_TocOuter"[^>]*>[\s\S]*<w:hyperlink[^>]*w:anchor="_TocInner"/);
  });

  it('keeps adjacent hyperlinks to the same target separate and deterministic', async () => {
    const link = (rid: string, label: string) => `<w:hyperlink r:id="${rid}">${r(label)}</w:hyperlink>`;
    const orig = await word(p(`${link('rId80', 'Alpha ')}${link('rId81', 'Beta')}`), {
      relationships: `<Relationship Id="rId80" Type="${HYPERLINK_REL}" Target="https://example.com" TargetMode="External"/><Relationship Id="rId81" Type="${HYPERLINK_REL}" Target="https://example.com" TargetMode="External"/>`,
    });
    const mod = await word(p(`${link('rId80', 'Alpha ')}${link('rId81', 'Gamma')}`), {
      relationships: `<Relationship Id="rId80" Type="${HYPERLINK_REL}" Target="https://example.com" TargetMode="External"/><Relationship Id="rId81" Type="${HYPERLINK_REL}" Target="https://example.com" TargetMode="External"/>`,
    });
    const { docXml } = await verifyBoth(orig, mod);
    expect((docXml.match(/<w:hyperlink\b/g) ?? []).length).toBe(2);
    const out1 = compare_docx(orig, mod, JSON.stringify({ date: '2026-12-28T08:00:00Z' }));
    const out2 = compare_docx(orig, mod, JSON.stringify({ date: '2026-12-28T08:00:00Z' }));
    expect(sha256(out1)).toBe(sha256(out2));
  });

  it('bridges deleted plain text between fragments of a single modified hyperlink', async () => {
    const orig = await word(p(r('Human Tissue and Biological Samples')));
    const mod = await word(p(`<w:hyperlink w:anchor="_Def1">${r('Human Biological Samples')}</w:hyperlink>`));
    const { docXml } = await verifyBoth(orig, mod);
    const linkMatches = docXml.match(/<w:hyperlink\b/g) ?? [];
    expect(linkMatches.length).toBe(1);
  });

  it('does not duplicate words across digit+comma or digit+period boundaries', async () => {
    const orig = await word(p(r('Under the Companies Act 2006, or disqualified under Section 3. Technical Proposal.')));
    const mod = await word(p(r('Under the Companies Act or is disqualified under Section – Technical Proposal.')));
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).not.toContain('or or');
    expect(docXml).not.toContain('– –');
  });

  it('emits w:rPrChange when run splits differ but plain text matches (10⁶ -> 106)', async () => {
    const orig = await word(p(`${r('Value ')}${r('10')}${r('6', '<w:vertAlign w:val="superscript"/>')}`));
    const mod = await word(p(r('Value 106')));
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).toContain('rPrChange');
  });

  it('coalesces split plain text tokens when unchanged', async () => {
    const orig = await word(p(r('the agreement')));
    const mod = await word(p(`${r('th')}${r('e agreement')}`));
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).not.toContain('<w:del');
    expect(docXml).not.toContain('<w:ins');
  });

  it('reconciles multi-section headers and footers across deleted cover sections (two-view)', async () => {
    const orig = await word(
      p(r('Cover'), sect('<w:headerReference w:type="default" r:id="rId90"/>')) +
        p(r('Section 1 body'), sect('<w:headerReference w:type="first" r:id="rId91"/>')) +
        p(r('End of agreement')) +
        sect(),
      {
        files: {
          'word/header90.xml': hdrXml(p(r('Cover Header'))),
          'word/header91.xml': hdrXml(p(r('Body First Header'))),
        },
        relationships:
          `<Relationship Id="rId90" Type="${HEADER_REL}" Target="header90.xml"/>` +
          `<Relationship Id="rId91" Type="${HEADER_REL}" Target="header91.xml"/>`,
        overrides:
          `<Override PartName="/word/header90.xml" ContentType="${HEADER_CT}"/>` +
          `<Override PartName="/word/header91.xml" ContentType="${HEADER_CT}"/>`,
      },
    );
    const mod = await word(
      p(r('Section 1 body'), sect('<w:headerReference w:type="default" r:id="rId92"/>')) +
        p(r('End of agreement')) +
        sect(),
      {
        files: {
          'word/header92.xml': hdrXml(p(r('New Body Header'))),
        },
        relationships: `<Relationship Id="rId92" Type="${HEADER_REL}" Target="header92.xml"/>`,
        overrides: `<Override PartName="/word/header92.xml" ContentType="${HEADER_CT}"/>`,
      },
    );
    await verifyBoth(orig, mod);
  });

  it('picks the matching-formatting footer stream in static redlines when two footers share text', async () => {
    const orig = await word(
      p(r('Part 1'), sect('<w:footerReference w:type="first" r:id="rId90"/>')) +
        p(r('Part 2')) +
        sect('<w:footerReference w:type="first" r:id="rId91"/>'),
      {
        files: {
          'word/footer90.xml': ftrXml(p(`${r('Page ')}${r('1', '<w:b/>')}`)),
          'word/footer91.xml': ftrXml(p(`${r('Page ')}${r('1')}`)),
        },
        relationships:
          `<Relationship Id="rId90" Type="${FOOTER_REL}" Target="footer90.xml"/>` +
          `<Relationship Id="rId91" Type="${FOOTER_REL}" Target="footer91.xml"/>`,
        overrides:
          `<Override PartName="/word/footer90.xml" ContentType="${FOOTER_CT}"/>` +
          `<Override PartName="/word/footer91.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const mod = await word(p(r('Part 2')) + sect('<w:footerReference w:type="first" r:id="rId92"/>'), {
      files: {
        'word/footer92.xml': ftrXml(p(`${r('Page ')}${r('1')}`)),
      },
      relationships: `<Relationship Id="rId92" Type="${FOOTER_REL}" Target="footer92.xml"/>`,
      overrides: `<Override PartName="/word/footer92.xml" ContentType="${FOOTER_CT}"/>`,
    });
    await verifyBoth(orig, mod);
  });

  it('expands tracked w:fldSimple into complex fields so w:instr stays inside w:ins/w:del', async () => {
    const orig = await word(p(r('Header line')));
    const mod = await word(`${p(r('Header line'))}${p('<w:fldSimple w:instr=" DOCVARIABLE FooterText \\* MERGEFORMAT "><w:r><w:t>L/123</w:t></w:r></w:fldSimple>')}`);
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).toMatch(/<w:ins[^>]*>[\s\S]*<w:instrText[^>]*>[\s\S]*DOCVARIABLE FooterText[\s\S]*<\/w:ins>/);
    expect(docXml).not.toMatch(/<w:fldSimple[^>]*DOCVARIABLE/);
  });

  it('handles original-only and modified-only endnote separators accurately', async () => {
    const orig = await word(p(r('Contract body')), {
      files: {
        'word/endnotes.xml': notesXml('endnotes', `<w:endnote w:type="separator" w:id="-1">${p(r('---'))}</w:endnote>`),
      },
      relationships: `<Relationship Id="rId95" Type="${ENDNOTES_REL}" Target="endnotes.xml"/>`,
      overrides: `<Override PartName="/word/endnotes.xml" ContentType="${ENDNOTES_CT}"/>`,
    });
    const mod = await word(p(r('Contract body')));
    await verifyBoth(orig, mod);
    await verifyBoth(mod, orig);
  });

  it('prevents duplicate footnote IDs when remapped IDs collide with higher original IDs', async () => {
    const fnRef = (id: string) => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    const orig = await word(p(`${r('First')}${fnRef('1')} ${r('Second')}${fnRef('2')}`), {
      files: {
        'word/footnotes.xml': notesXml(
          'footnotes',
          `<w:footnote w:type="separator" w:id="-1">${p('')}</w:footnote>` +
            `<w:footnote w:id="1">${p(r('Orig Note 1'))}</w:footnote>` +
            `<w:footnote w:id="2">${p(r('Orig Note 2'))}</w:footnote>`,
        ),
      },
      relationships: `<Relationship Id="rId96" Type="${FOOTNOTES_REL}" Target="footnotes.xml"/>`,
      overrides: `<Override PartName="/word/footnotes.xml" ContentType="${FOOTNOTES_CT}"/>`,
    });
    const mod = await word(p(`${r('Changed')}${fnRef('1')}`), {
      files: {
        'word/footnotes.xml': notesXml(
          'footnotes',
          `<w:footnote w:type="separator" w:id="-1">${p('')}</w:footnote>` +
            `<w:footnote w:id="1">${p(r('Mod Note 1'))}</w:footnote>`,
        ),
      },
      relationships: `<Relationship Id="rId96" Type="${FOOTNOTES_REL}" Target="footnotes.xml"/>`,
      overrides: `<Override PartName="/word/footnotes.xml" ContentType="${FOOTNOTES_CT}"/>`,
    });
    const { files } = await verifyBoth(orig, mod);
    const fnXml = decoder.decode(files.get('word/footnotes.xml')!);
    const ids = [...fnXml.matchAll(/<w:footnote\b[^>]*w:id="([^"]+)"/g)].map((m) => m[1]!);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it('accepts deleted TOC w:sdt containing w:hyperlink-wrapped w:del without leaving a blank line (TS + Rust)', async () => {
    const orig = await word(
      `<w:sdt><w:sdtPr><w:alias w:val="TOC"/></w:sdtPr><w:sdtContent>` +
        `<w:p><w:pPr><w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>` +
        `<w:hyperlink w:anchor="_Toc1"><w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Old Entry</w:delText></w:r></w:del></w:hyperlink></w:p>` +
        `</w:sdtContent></w:sdt>${p(r('Surviving Clause'))}`,
    );
    const mod = await word(p(r('Surviving Clause')));
    await verifyBoth(orig, mod);

    // Also verify TS acceptTrackedChanges drops the emptied TOC sdt cleanly.
    const acceptedTs = await acceptTrackedChanges(orig);
    const tsFiles = await unzip(acceptedTs);
    const tsDoc = decoder.decode(tsFiles.get('word/document.xml')!);
    expect(tsDoc).not.toContain('Old Entry');
    expect(tsDoc).not.toContain('<w:sdt');
  });

  it('drops a deleted paragraph mark sectPr when accepting tracked changes (matching Checker)', async () => {
    const orig = await word(
      p(r('Lead '), `<w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>${sect()}`) +
        p(r('Body')) +
        sect(),
    );
    const mod = await word(p(r('Lead Body')) + sect());
    await verifyBoth(orig, mod);
  });

  it('skips smartTagPr/customXmlPr and carries w15 numbering prefixes without unbound XML errors', async () => {
    const origNum = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}" xmlns:w15="${W15}">` +
      `<w:abstractNum w:abstractNumId="1" w15:restartNumberingAfterBreak="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%1)"/></w:lvl></w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
    const modNum = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">` +
      `<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>` +
      `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`;
    const orig = await word(
      p(`<w:smartTag w:uri="u" w:element="city"><w:smartTagPr><w:attr w:name="k" w:val="v"/></w:smartTagPr>${r('London')}</w:smartTag>`, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'),
      {
        numbering: origNum,
        relationships: `<Relationship Id="rId97" Type="${R}/numbering" Target="numbering.xml"/>`,
        overrides: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
      },
    );
    const mod = await word(p(r('Manchester'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'), {
      numbering: modNum,
      relationships: `<Relationship Id="rId97" Type="${R}/numbering" Target="numbering.xml"/>`,
      overrides: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
    });
    const { files } = await verifyBoth(orig, mod);
    const outNum = decoder.decode(files.get('word/numbering.xml')!);
    expect(outNum).toContain(`xmlns:w15="${W15}"`);
  });

  it('ignores invisible complex-script font size changes on Latin-only text', async () => {
    const orig = await word(p(r('Plain clause text')), {
      styles: `<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:rPr><w:sz w:val="22"/><w:szCs w:val="24"/></w:rPr></w:style>`,
    });
    const mod = await word(p(r('Plain clause text')), {
      styles: `<w:style w:type="paragraph" w:styleId="Clause"><w:name w:val="Clause"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style>`,
    });
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).not.toContain('rPrChange');
  });

  it('preserves v:shapetype templates while deduplicating colliding VML v:shape IDs and syncing o:OLEObject/@ShapeID', async () => {
    const shapeRun = (shapeId: string, label: string) =>
      `<w:r><w:object><v:shapetype id="_x0000_t75"/><v:shape id="${shapeId}" type="#_x0000_t75"/><o:OLEObject ShapeID="${shapeId}"/></w:object></w:r>${r(label)}`;
    const orig = await word(p(shapeRun('_x0000_i1028', ' old')));
    const mod = await word(p(shapeRun('_x0000_i1028', ' new')));
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).toContain('id="_x0000_t75"');
    const shapeIds = [...docXml.matchAll(/<v:shape\b[^>]*id="([^"]+)"/g)].map((m) => m[1]!);
    expect(new Set(shapeIds).size).toBe(shapeIds.length);
  });

  it('strips original top-level bookmarkStart/End markers between deleted paragraphs to prevent ID collisions', async () => {
    const orig = await word(
      p(r('Deleted paragraph one')) +
        '<w:bookmarkStart w:id="8" w:name="OrigOnly"/>' +
        '<w:bookmarkEnd w:id="8"/>' +
        p(r('Deleted paragraph two')),
    );
    const mod = await word(
      '<w:bookmarkStart w:id="8" w:name="ModOnly"/>' +
        p(r('Replacement paragraph')) +
        '<w:bookmarkEnd w:id="8"/>',
    );
    const { docXml } = await verifyBoth(orig, mod);
    const bmStarts = [...docXml.matchAll(/<w:bookmarkStart\b[^>]*w:id="8"/g)];
    expect(bmStarts.length).toBe(1);
  });

  it('ignores non-content w:sdtPr metadata (w14:checkbox) when settling paragraph marks in static redlines', async () => {
    const orig = await word(p(r('Original opening clause.')));
    const checkboxSdt =
      `<w:sdt><w:sdtPr><w:id w:val="12345"/><w14:checkbox><w14:checked w14:val="0"/></w14:checkbox></w:sdtPr>` +
      `<w:sdtEndPr/><w:sdtContent>${r('☐')}</w:sdtContent></w:sdt>`;
    const mod = await word(
      p(r('Original opening clause.')) +
        p(`${checkboxSdt}${r(' Please check this box')}`) +
        p(r('Follow-up clause.')),
    );
    await verifyBoth(orig, mod);
  });

  it('keeps v:shapetype available in both Accept All and Reject All without duplicate IDs when moved into w:ins', async () => {
    const firstBox = (withType: boolean) =>
      `<w:r><w:pict>${withType ? '<v:shapetype id="_x0000_t202" coordsize="21600,21600"/>' : ''}<v:shape id="_x0000_s1025" type="#_x0000_t202"/></w:pict></w:r>`;
    const secondBox = (withType: boolean) =>
      `<w:r><w:pict>${withType ? '<v:shapetype id="_x0000_t202" coordsize="21600,21600"/>' : ''}<v:shape id="_x0000_s1026" type="#_x0000_t202"/></w:pict></w:r>`;
    const orig = await word(p(r('Intro')) + p(`${secondBox(true)}${r('Surviving box')}`));
    const mod = await word(
      p(r('Intro')) +
        p(`${firstBox(true)}${r('Inserted box')}`) +
        p(`${secondBox(false)}${r('Surviving box')}`),
    );
    const { docXml } = await verifyBoth(orig, mod);
    const defs = [...docXml.matchAll(/<v:shapetype\b[^>]*id="_x0000_t202"/g)];
    expect(defs.length).toBe(1);
  });

  it('compacts removed empty/space pieces cleanly inside settleMarks without throwing', async () => {
    const orig = await word(
      p(`${r('First line ')}`) +
        p(`${r('Second line')}`) +
        p(`${r('Third line')}`),
    );
    const mod = await word(
      p(`${r('First line')}${r('Second line')}`) +
        p(`${r('Third line')}`),
    );
    await verifyBoth(orig, mod);
  });
});

