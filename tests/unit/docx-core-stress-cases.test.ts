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

  // --- Failing-first tests for PR #76 six faults ---

  it('remaps w:numId on copied original-only styles so deleted clauses keep their original list format', async () => {
    const origNum =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">` +
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>';
    const modNum =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">` +
      '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%1)"/></w:lvl></w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>';
    const orig = await word(
      p(r('Deleted numbered clause one'), '<w:pStyle w:val="OrigClauseList"/>') +
        p(r('Deleted numbered clause two'), '<w:pStyle w:val="OrigClauseList"/>') +
        p(r('Surviving clause')),
      {
        styles:
          '<w:style w:type="paragraph" w:styleId="OrigClauseList"><w:name w:val="OrigClauseList"/>' +
          '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>',
        numbering: origNum,
        relationships: `<Relationship Id="rId97" Type="${R}/numbering" Target="numbering.xml"/>`,
        overrides: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
      },
    );
    const mod = await word(
      p(r('Modified lettered item'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') +
        p(r('Surviving clause')),
      {
        numbering: modNum,
        relationships: `<Relationship Id="rId97" Type="${R}/numbering" Target="numbering.xml"/>`,
        overrides: '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
      },
    );
    const { files } = await verifyBoth(orig, mod);
    const stylesDoc = new DOMParser().parseFromString(decoder.decode(files.get('word/styles.xml')!), 'application/xml');
    const numDoc = new DOMParser().parseFromString(decoder.decode(files.get('word/numbering.xml')!), 'application/xml');
    const findStyleNumId = (styleId: string): string | null => {
      const styles = stylesDoc.getElementsByTagNameNS(W, 'style');
      for (let i = 0; i < styles.length; i++) {
        const s = styles.item(i)!;
        if (s.getAttributeNS(W, 'styleId') === styleId || s.getAttribute('w:styleId') === styleId) {
          const nid = s.getElementsByTagNameNS(W, 'numId').item(0);
          return nid ? nid.getAttributeNS(W, 'val') || nid.getAttribute('w:val') : null;
        }
      }
      return null;
    };
    const numFmtFor = (numId: string): string | null => {
      const nums = numDoc.getElementsByTagNameNS(W, 'num');
      let absId: string | null = null;
      for (let i = 0; i < nums.length; i++) {
        const n = nums.item(i)!;
        if ((n.getAttributeNS(W, 'numId') || n.getAttribute('w:numId')) === numId) {
          const ref = n.getElementsByTagNameNS(W, 'abstractNumId').item(0);
          absId = ref ? ref.getAttributeNS(W, 'val') || ref.getAttribute('w:val') : null;
        }
      }
      if (!absId) return null;
      const absList = numDoc.getElementsByTagNameNS(W, 'abstractNum');
      for (let i = 0; i < absList.length; i++) {
        const a = absList.item(i)!;
        if ((a.getAttributeNS(W, 'abstractNumId') || a.getAttribute('w:abstractNumId')) === absId) {
          const fmt = a.getElementsByTagNameNS(W, 'numFmt').item(0);
          const txt = a.getElementsByTagNameNS(W, 'lvlText').item(0);
          return `${fmt?.getAttributeNS(W, 'val') || fmt?.getAttribute('w:val')}:${txt?.getAttributeNS(W, 'val') || txt?.getAttribute('w:val')}`;
        }
      }
      return null;
    };

    const copiedNumId = findStyleNumId('OrigClauseList');
    expect(copiedNumId, 'OrigClauseList style should carry a numId').toBeTruthy();
    expect(copiedNumId, 'Copied style must not point at modified list 1').not.toBe('1');
    expect(numFmtFor(copiedNumId!)).toBe('decimal:%1.');
    expect(numFmtFor('1')).toBe('lowerLetter:(%1)');
  });

  it('emits explicit header/footer references on surviving sections after deleted or inserted middle sections', async () => {
    const inspectLastSectionSlot = (files: Map<string, Uint8Array>, kind: 'header' | 'footer'): { rid: string | null; text: string | null } => {
      const doc = new DOMParser().parseFromString(decoder.decode(files.get('word/document.xml')!), 'application/xml');
      const body = doc.getElementsByTagNameNS(W, 'body').item(0)!;
      const sectPrs = body.getElementsByTagNameNS(W, 'sectPr');
      const lastSect = sectPrs.item(sectPrs.length - 1)!;
      const refs = lastSect.getElementsByTagNameNS(W, `${kind}Reference`);
      let rid: string | null = null;
      for (let i = 0; i < refs.length; i++) {
        const ref = refs.item(i)!;
        if ((ref.getAttributeNS(W, 'type') || ref.getAttribute('w:type')) === 'default') {
          rid = ref.getAttributeNS(R, 'id') || ref.getAttribute('r:id');
        }
      }
      if (!rid) return { rid: null, text: null };
      const rels = new DOMParser().parseFromString(decoder.decode(files.get('word/_rels/document.xml.rels')!), 'application/xml');
      const relEls = rels.getElementsByTagName('Relationship');
      let target: string | null = null;
      for (let i = 0; i < relEls.length; i++) {
        if (relEls.item(i)!.getAttribute('Id') === rid) target = relEls.item(i)!.getAttribute('Target');
      }
      if (!target) return { rid, text: null };
      const partPath = target.startsWith('/') ? target.slice(1) : `word/${target}`;
      const partBytes = files.get(partPath);
      return { rid, text: partBytes ? decoder.decode(partBytes) : null };
    };

    // Case A: Deleted middle section with its own header; last section inherits H1 in mod and H2 in orig.
    const origDelHdr = await word(
      p(r('Section 1'), sect('<w:headerReference w:type="default" r:id="rId90"/>')) +
        p(r('Middle removed section'), sect('<w:headerReference w:type="default" r:id="rId91"/>')) +
        p(r('Final section')) +
        sect(),
      {
        files: {
          'word/header90.xml': hdrXml(p(r('First Header'))),
          'word/header91.xml': hdrXml(p(r('Middle Header'))),
        },
        relationships:
          `<Relationship Id="rId90" Type="${HEADER_REL}" Target="header90.xml"/>` +
          `<Relationship Id="rId91" Type="${HEADER_REL}" Target="header91.xml"/>`,
        overrides:
          `<Override PartName="/word/header90.xml" ContentType="${HEADER_CT}"/>` +
          `<Override PartName="/word/header91.xml" ContentType="${HEADER_CT}"/>`,
      },
    );
    const modDelHdr = await word(
      p(r('Section 1'), sect('<w:headerReference w:type="default" r:id="rId90"/>')) +
        p(r('Final section')) +
        sect(),
      {
        files: { 'word/header90.xml': hdrXml(p(r('First Header'))) },
        relationships: `<Relationship Id="rId90" Type="${HEADER_REL}" Target="header90.xml"/>`,
        overrides: `<Override PartName="/word/header90.xml" ContentType="${HEADER_CT}"/>`,
      },
    );
    const viewText = (xml: string, view: 'acc' | 'rej'): string => {
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const walk = (n: Node): string => {
        if (n.nodeType === 3) return n.nodeValue ?? '';
        if (n.nodeType !== 1) return '';
        const el = n as Element;
        const ln = el.localName;
        if (view === 'acc' && (ln === 'del' || ln === 'moveFrom')) return '';
        if (view === 'rej' && (ln === 'ins' || ln === 'moveTo')) return '';
        let s = '';
        for (let c = el.firstChild; c; c = c.nextSibling) s += walk(c);
        return s;
      };
      return walk(doc.documentElement as unknown as Node);
    };

    const delHdrOut = await verifyBoth(origDelHdr, modDelHdr);
    const delHdrLast = inspectLastSectionSlot(delHdrOut.files, 'header');
    expect(delHdrLast.rid, 'Surviving last section must declare explicit headerReference after deleted middle header').toBeTruthy();
    expect(viewText(delHdrLast.text!, 'acc')).toContain('First Header');
    expect(viewText(delHdrLast.text!, 'rej')).toContain('Middle Header');

    // Case B: Deleted middle section with its own footer; last section inherits F1 in mod and F2 in orig.
    const origDelFtr = await word(
      p(r('Section 1'), sect('<w:footerReference w:type="default" r:id="rId90"/>')) +
        p(r('Middle removed section'), sect('<w:footerReference w:type="default" r:id="rId91"/>')) +
        p(r('Final section')) +
        sect(),
      {
        files: {
          'word/footer90.xml': ftrXml(p(r('First Footer'))),
          'word/footer91.xml': ftrXml(p(r('Middle Footer'))),
        },
        relationships:
          `<Relationship Id="rId90" Type="${FOOTER_REL}" Target="footer90.xml"/>` +
          `<Relationship Id="rId91" Type="${FOOTER_REL}" Target="footer91.xml"/>`,
        overrides:
          `<Override PartName="/word/footer90.xml" ContentType="${FOOTER_CT}"/>` +
          `<Override PartName="/word/footer91.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const modDelFtr = await word(
      p(r('Section 1'), sect('<w:footerReference w:type="default" r:id="rId90"/>')) +
        p(r('Final section')) +
        sect(),
      {
        files: { 'word/footer90.xml': ftrXml(p(r('First Footer'))) },
        relationships: `<Relationship Id="rId90" Type="${FOOTER_REL}" Target="footer90.xml"/>`,
        overrides: `<Override PartName="/word/footer90.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const delFtrOut = await verifyBoth(origDelFtr, modDelFtr);
    const delFtrLast = inspectLastSectionSlot(delFtrOut.files, 'footer');
    expect(delFtrLast.rid, 'Surviving last section must declare explicit footerReference after deleted middle footer').toBeTruthy();
    expect(viewText(delFtrLast.text!, 'acc')).toContain('First Footer');
    expect(viewText(delFtrLast.text!, 'rej')).toContain('Middle Footer');

    // Case C: Inserted middle section with its own header & footer; last section inherits H2/F2 in mod and H1/F1 in orig.
    const origIns = await word(
      p(r('Section 1'), sect('<w:headerReference w:type="default" r:id="rId90"/><w:footerReference w:type="default" r:id="rId92"/>')) +
        p(r('Final section')) +
        sect(),
      {
        files: {
          'word/header90.xml': hdrXml(p(r('First Header'))),
          'word/footer92.xml': ftrXml(p(r('First Footer'))),
        },
        relationships:
          `<Relationship Id="rId90" Type="${HEADER_REL}" Target="header90.xml"/>` +
          `<Relationship Id="rId92" Type="${FOOTER_REL}" Target="footer92.xml"/>`,
        overrides:
          `<Override PartName="/word/header90.xml" ContentType="${HEADER_CT}"/>` +
          `<Override PartName="/word/footer92.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const modIns = await word(
      p(r('Section 1'), sect('<w:headerReference w:type="default" r:id="rId90"/><w:footerReference w:type="default" r:id="rId92"/>')) +
        p(r('Middle inserted section'), sect('<w:headerReference w:type="default" r:id="rId91"/><w:footerReference w:type="default" r:id="rId93"/>')) +
        p(r('Final section')) +
        sect(),
      {
        files: {
          'word/header90.xml': hdrXml(p(r('First Header'))),
          'word/header91.xml': hdrXml(p(r('Inserted Header'))),
          'word/footer92.xml': ftrXml(p(r('First Footer'))),
          'word/footer93.xml': ftrXml(p(r('Inserted Footer'))),
        },
        relationships:
          `<Relationship Id="rId90" Type="${HEADER_REL}" Target="header90.xml"/>` +
          `<Relationship Id="rId91" Type="${HEADER_REL}" Target="header91.xml"/>` +
          `<Relationship Id="rId92" Type="${FOOTER_REL}" Target="footer92.xml"/>` +
          `<Relationship Id="rId93" Type="${FOOTER_REL}" Target="footer93.xml"/>`,
        overrides:
          `<Override PartName="/word/header90.xml" ContentType="${HEADER_CT}"/>` +
          `<Override PartName="/word/header91.xml" ContentType="${HEADER_CT}"/>` +
          `<Override PartName="/word/footer92.xml" ContentType="${FOOTER_CT}"/>` +
          `<Override PartName="/word/footer93.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const insOut = await verifyBoth(origIns, modIns);
    const insHdrLast = inspectLastSectionSlot(insOut.files, 'header');
    const insFtrLast = inspectLastSectionSlot(insOut.files, 'footer');
    expect(insHdrLast.rid, 'Surviving last section must declare explicit headerReference after inserted middle header').toBeTruthy();
    expect(viewText(insHdrLast.text!, 'acc')).toContain('Inserted Header');
    expect(viewText(insHdrLast.text!, 'rej')).toContain('First Header');
    expect(insFtrLast.rid, 'Surviving last section must declare explicit footerReference after inserted middle footer').toBeTruthy();
    expect(viewText(insFtrLast.text!, 'acc')).toContain('Inserted Footer');
    expect(viewText(insFtrLast.text!, 'rej')).toContain('First Footer');
  });

  it('keeps a single w:sdt without duplicating its id when a form field content is replaced wholly', async () => {
    const field = (text: string) =>
      `<w:sdt><w:sdtPr><w:id w:val="77"/></w:sdtPr><w:sdtContent>${r(text)}</w:sdtContent></w:sdt>`;
    const orig = await word(p(`${r('Between ')}${field('[Name of party]')}${r(' and the supplier.')}`));
    const mod = await word(p(`${r('Between ')}${field('Acme Limited')}${r(' and the supplier.')}`));
    const { docXml } = await verifyBoth(orig, mod);
    expect((docXml.match(/<w:sdt\b/g) ?? []).length).toBe(1);
    expect((docXml.match(/w:id w:val="77"/g) ?? []).length).toBe(1);
    expect(docXml).toMatch(/<w:sdt\b[\s\S]*?<w:del[\s\S]*?\[Name of party\][\s\S]*?<\/w:del>[\s\S]*?<w:ins[\s\S]*?Acme Limited[\s\S]*?<\/w:ins>[\s\S]*?<\/w:sdt>/);
  });

  it('preserves row-level w:sdt wrappers in an unchanged repeating-section table', async () => {
    const row = (label: string, val: string) =>
      `<w:tr><w:tc>${p(r(label))}</w:tc><w:tc>${p(r(val))}</w:tc></w:tr>`;
    const repeatingTable =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
      '<w:sdt><w:sdtPr><w:id w:val="100"/><w15:repeatingSection/></w:sdtPr><w:sdtContent>' +
      `<w:sdt><w:sdtPr><w:id w:val="101"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>${row('Party A', 'Alpha Ltd')}</w:sdtContent></w:sdt>` +
      `<w:sdt><w:sdtPr><w:id w:val="102"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>${row('Party B', 'Beta Ltd')}</w:sdtContent></w:sdt>` +
      '</w:sdtContent></w:sdt></w:tbl>';
    const orig = await word(`${repeatingTable}${p(r('Closing clause.'))}`);
    const mod = await word(`${repeatingTable}${p(r('Closing clause.'))}${p(r('Added schedule note.'))}`);
    const { docXml } = await verifyBoth(orig, mod);
    expect(docXml).toContain('w:val="100"');
    expect(docXml).toContain('w:val="101"');
    expect(docXml).toContain('w:val="102"');
    expect((docXml.match(/<w:sdt\b/g) ?? []).length).toBe(3);
  });

  it('tracks added, deleted, and moved form fields with customXml*RangeStart/End so accept and reject leave no empty w:sdt', async () => {
    const inlineSdt = (id: string, text: string) =>
      `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${r(text)}</w:sdtContent></w:sdt>`;
    const orig = await word(
      p(`${r('Keep ')}${inlineSdt('201', 'LegacyRemoved')}${r(' here.')}`) +
        p(`${r('Section intro: ')}${inlineSdt('203', 'Relocated governing clause value')}${r(' applies to all orders.')}`) +
        p(r('Middle paragraph one that stays unchanged for context.')) +
        p(r('Middle paragraph two that stays unchanged for context.')) +
        p(r('End of contract.')),
    );
    const mod = await word(
      p(`${r('Keep ')}${inlineSdt('202', 'FreshlyAdded')}${r(' here.')}`) +
        p(r('Middle paragraph one that stays unchanged for context.')) +
        p(r('Middle paragraph two that stays unchanged for context.')) +
        p(`${r('Section intro: ')}${inlineSdt('203', 'Relocated governing clause value')}${r(' applies to all orders.')}`) +
        p(r('End of contract.')),
    );
    const { output, docXml } = await verifyBoth(orig, mod);

    // Expect customXml*RangeStart/End markers around deleted, added, and moved fields (two pairs per edge).
    expect((docXml.match(/<w:customXmlDelRangeStart\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlDelRangeEnd\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlInsRangeStart\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlInsRangeEnd\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlMoveFromRangeStart\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlMoveFromRangeEnd\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlMoveToRangeStart\b/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect((docXml.match(/<w:customXmlMoveToRangeEnd\b/g) ?? []).length).toBeGreaterThanOrEqual(2);

    // Verify Accept All via TS acceptTrackedChanges leaves no empty w:sdt and drops deleted/moveFrom shells.
    const accepted = await acceptTrackedChanges(output);
    const accFiles = await unzip(accepted);
    const accDoc = new DOMParser().parseFromString(decoder.decode(accFiles.get('word/document.xml')!), 'application/xml');
    const accSdts = accDoc.getElementsByTagNameNS(W, 'sdt');
    const accIds: string[] = [];
    for (let i = 0; i < accSdts.length; i++) {
      const sdt = accSdts.item(i)!;
      const idEl = sdt.getElementsByTagNameNS(W, 'id').item(0);
      const id = idEl ? idEl.getAttributeNS(W, 'val') || idEl.getAttribute('w:val') || '' : '';
      accIds.push(id);
      const content = sdt.getElementsByTagNameNS(W, 'sdtContent').item(0);
      expect(content?.textContent?.trim(), `Accepted w:sdt ${id} must not be empty`).toBeTruthy();
    }
    expect(accIds).not.toContain('201');
    expect(accIds).toContain('202');
    expect(accIds.filter((x) => x === '203').length).toBe(1);

    // Simulate Reject All: verify every surviving w:sdt opening edge in rejected view is not trapped inside
    // customXmlInsRangeStart/MoveToRangeStart with empty content.
    const outDoc = new DOMParser().parseFromString(docXml, 'application/xml');
    const activeIns = new Set<string>();
    const activeMt = new Set<string>();
    const hasRejContent = (el: Element): boolean => {
      const walk = (node: Element, inRej: boolean): boolean => {
        for (let c = node.firstChild; c; c = c.nextSibling) {
          if (c.nodeType !== 1) continue;
          const ce = c as Element;
          const ln = ce.localName;
          if (ln === 'sdtPr' || ln === 'sdtEndPr' || ln === 'pPr' || ln === 'rPr' || ln?.includes('Range')) continue;
          if (ln === 'ins' || ln === 'moveTo') continue;
          if (ln === 'del' || ln === 'moveFrom') {
            if (walk(ce, true)) return true;
          } else if (ln === 'r') {
            if (inRej && ce.textContent && ce.textContent.length > 0) return true;
          } else if (walk(ce, inRej)) {
            return true;
          }
        }
        return false;
      };
      const sc = el.getElementsByTagNameNS(W, 'sdtContent').item(0);
      return sc ? walk(sc, true) : false;
    };
    const walkReject = (el: Element) => {
      for (let c = el.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1) continue;
        const ce = c as Element;
        const ln = ce.localName;
        const id = ce.getAttributeNS(W, 'id') || ce.getAttribute('w:id') || '';
        if (ln === 'customXmlInsRangeStart') activeIns.add(id);
        else if (ln === 'customXmlInsRangeEnd') activeIns.delete(id);
        else if (ln === 'customXmlMoveToRangeStart') activeMt.add(id);
        else if (ln === 'customXmlMoveToRangeEnd') activeMt.delete(id);
        else if (ln === 'sdt') {
          const isTrackedAddedOrMovedTo = activeIns.size > 0 || activeMt.size > 0;
          if (!isTrackedAddedOrMovedTo) {
            expect(hasRejContent(ce), 'Untracked w:sdt must not be empty after Reject All').toBe(true);
          }
        }
        walkReject(ce);
      }
    };
    walkReject(outDoc.documentElement as unknown as Element);
  });

  it('accepts a deleted paragraph mark before a wholly deleted block w:sdt identically to TypeScript and Checker', async () => {
    const orig = await word(
      p(r('Lead '), '<w:rPr><w:del w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr>') +
        '<w:sdt><w:sdtPr><w:id w:val="300"/></w:sdtPr><w:sdtContent>' +
        '<w:p><w:pPr><w:rPr><w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr>' +
        '<w:del w:id="3" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Gone</w:delText></w:r></w:del></w:p>' +
        '</w:sdtContent></w:sdt>' +
        p(r('Tail')),
    );
    const acceptedTs = await acceptTrackedChanges(orig);
    const tsFiles = await unzip(acceptedTs);
    const tsDocXml = decoder.decode(tsFiles.get('word/document.xml')!);

    // Compare original (with tracked changes) against TypeScript's accepted view:
    // if Rust's accept agrees with TypeScript (and the Checker), there must be ZERO diffs.
    const { docXml } = await verifyBoth(orig, acceptedTs);
    expect(docXml).not.toContain('<w:del');
    expect(docXml).not.toContain('<w:ins');
    expect(tsDocXml).toContain('Lead ');
    expect(tsDocXml).toContain('Tail');
    expect(tsDocXml).not.toContain('Gone');
  });

  // --- Failing-first tests for 4 new PR #76 faults (post-783e3e6 re-test) ---

  it('preserves later block and inline w:sdt fields when accepting a struck-out block field (TS + Rust)', async () => {
    const dt = '2026-01-01T00:00:00Z';
    const trackedDoc = await word(
      `<w:customXmlDelRangeStart w:id="10" w:author="A" w:date="${dt}"/>` +
        '<w:sdt><w:sdtPr><w:id w:val="500"/></w:sdtPr><w:sdtContent>' +
        '<w:customXmlDelRangeEnd w:id="10"/>' +
        `<w:p><w:pPr><w:rPr><w:del w:id="11" w:author="A" w:date="${dt}"/></w:rPr></w:pPr>` +
        `<w:del w:id="12" w:author="A" w:date="${dt}"><w:r><w:delText>Deleted TOC</w:delText></w:r></w:del></w:p>` +
        `<w:customXmlDelRangeStart w:id="13" w:author="A" w:date="${dt}"/>` +
        '</w:sdtContent></w:sdt>' +
        '<w:customXmlDelRangeEnd w:id="13"/>' +
        // Also a nested MoveFrom struck-out block field.
        `<w:customXmlMoveFromRangeStart w:id="20" w:author="A" w:date="${dt}"/>` +
        '<w:sdt><w:sdtPr><w:id w:val="503"/></w:sdtPr><w:sdtContent>' +
        '<w:customXmlMoveFromRangeEnd w:id="20"/>' +
        `<w:customXmlMoveFromRangeStart w:id="21" w:author="A" w:date="${dt}"/>` +
        '<w:sdt><w:sdtPr><w:id w:val="504"/></w:sdtPr><w:sdtContent>' +
        '<w:customXmlMoveFromRangeEnd w:id="21"/>' +
        `<w:p><w:pPr><w:rPr><w:moveFrom w:id="22" w:author="A" w:date="${dt}"/></w:rPr></w:pPr>` +
        `<w:moveFrom w:id="23" w:author="A" w:date="${dt}"><w:r><w:delText>Moved away block</w:delText></w:r></w:moveFrom></w:p>` +
        `<w:customXmlMoveFromRangeStart w:id="24" w:author="A" w:date="${dt}"/>` +
        '</w:sdtContent></w:sdt>' +
        '<w:customXmlMoveFromRangeEnd w:id="24"/>' +
        `<w:customXmlMoveFromRangeStart w:id="25" w:author="A" w:date="${dt}"/>` +
        '</w:sdtContent></w:sdt>' +
        '<w:customXmlMoveFromRangeEnd w:id="25"/>' +
        `<w:sdt><w:sdtPr><w:id w:val="501"/></w:sdtPr><w:sdtContent>${p(r('Surviving block field'))}</w:sdtContent></w:sdt>` +
        p(`${r('Lead ')}<w:sdt><w:sdtPr><w:id w:val="502"/></w:sdtPr><w:sdtContent>${r('Surviving inline field')}</w:sdtContent></w:sdt>${r(' tail.')}`),
    );
    const cleanDoc = await word(
      `<w:sdt><w:sdtPr><w:id w:val="501"/></w:sdtPr><w:sdtContent>${p(r('Surviving block field'))}</w:sdtContent></w:sdt>` +
        p(`${r('Lead ')}<w:sdt><w:sdtPr><w:id w:val="502"/></w:sdtPr><w:sdtContent>${r('Surviving inline field')}</w:sdtContent></w:sdt>${r(' tail.')}`),
    );

    const sdtIdsOf = (xml: string): string[] =>
      [...xml.matchAll(/<w:sdtPr>[\s\S]*?<w:id\s+w:val="([^"]+)"/g)].map((m) => m[1]!);

    // TS acceptTrackedChanges must drop 500/503/504 and keep both 501 and 502 with zero dangling range markers.
    const acceptedTs = await acceptTrackedChanges(trackedDoc);
    const tsFiles = await unzip(acceptedTs);
    const tsDocXml = decoder.decode(tsFiles.get('word/document.xml')!);
    expect(sdtIdsOf(tsDocXml)).toEqual(['501', '502']);
    expect(tsDocXml).not.toMatch(/customXml(?:Ins|Del|MoveFrom|MoveTo)Range/);

    // Rust compare_docx with trackedDoc as original and as modified must keep 501 and 502 cleanly.
    const asOrig = await verifyBoth(trackedDoc, cleanDoc);
    expect(sdtIdsOf(asOrig.docXml)).toEqual(['501', '502']);
    expect(asOrig.docXml).not.toContain('<w:del');
    expect(asOrig.docXml).not.toContain('<w:ins');

    const asMod = await verifyBoth(cleanDoc, trackedDoc);
    expect(sdtIdsOf(asMod.docXml)).toEqual(['501', '502']);
    expect(asMod.docXml).not.toContain('<w:del');
    expect(asMod.docXml).not.toContain('<w:ins');
  });

  it('shades formatting changes on both output footers when one original footer is reused across sections', async () => {
    const orig = await word(
      p(r('Section 1 body'), sect('<w:footerReference w:type="default" r:id="rId90"/>')) +
        p(r('Section 2 body')) +
        sect('<w:footerReference w:type="default" r:id="rId90"/>'),
      {
        files: {
          'word/footer90.xml': ftrXml(p(r('Confidential', '<w:b/>'))),
        },
        relationships: `<Relationship Id="rId90" Type="${FOOTER_REL}" Target="footer90.xml"/>`,
        overrides: `<Override PartName="/word/footer90.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const mod = await word(
      p(r('Section 1 body'), sect('<w:footerReference w:type="default" r:id="rId92"/>')) +
        p(r('Section 2 body')) +
        sect('<w:footerReference w:type="default" r:id="rId93"/>'),
      {
        files: {
          'word/footer92.xml': ftrXml(p(r('Confidential'))),
          'word/footer93.xml': ftrXml(p(r('Confidential', '<w:i/>'))),
        },
        relationships:
          `<Relationship Id="rId92" Type="${FOOTER_REL}" Target="footer92.xml"/>` +
          `<Relationship Id="rId93" Type="${FOOTER_REL}" Target="footer93.xml"/>`,
        overrides:
          `<Override PartName="/word/footer92.xml" ContentType="${FOOTER_CT}"/>` +
          `<Override PartName="/word/footer93.xml" ContentType="${FOOTER_CT}"/>`,
      },
    );
    const made = await makeStaticRedline(
      compare_docx(orig, mod, JSON.stringify({ date: '2026-12-28T08:00:00Z' })),
      orig,
      COVER,
    );
    await verifyBoth(orig, mod);
    const stFiles = await unzip(made.docx);
    const confidentialFooters = [...stFiles.entries()]
      .filter(([name, bytes]) => /^word\/footer\d*\.xml$/.test(name) && decoder.decode(bytes).includes('Confidential'));
    expect(confidentialFooters.length).toBeGreaterThanOrEqual(2);
    for (const [name, bytes] of confidentialFooters) {
      expect(decoder.decode(bytes), `${name} must contain formatting-change shading (<w:shd)`).toContain('<w:shd ');
    }
  });

  it('keeps a repeating section intact when deleting or adding rows without merging separate repeating sections', async () => {
    const row = (label: string, val: string) =>
      `<w:tr><w:tc>${p(r(label))}</w:tc><w:tc>${p(r(val))}</w:tc></w:tr>`;
    const item = (id: string, label: string, val: string) =>
      `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>${row(label, val)}</w:sdtContent></w:sdt>`;
    const section = (id: string, items: string, tag = '') =>
      `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${tag ? `<w:tag w:val="${tag}"/>` : ''}<w15:repeatingSection/></w:sdtPr><w:sdtContent>${items}</w:sdtContent></w:sdt>`;
    const tbl = (inner: string) =>
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${inner}</w:tbl>`;

    const getId = (sdt: Element): string => {
      for (let c = sdt.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1 || (c as Element).localName !== 'sdtPr') continue;
        for (let cc = c.firstChild; cc; cc = cc.nextSibling) {
          if (cc.nodeType === 1 && (cc as Element).localName === 'id') {
            return (cc as Element).getAttributeNS(W, 'val') || (cc as Element).getAttribute('w:val') || '';
          }
        }
      }
      return '';
    };
    const isOuterSection = (sdt: Element): boolean => {
      for (let c = sdt.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1 || (c as Element).localName !== 'sdtPr') continue;
        for (let cc = c.firstChild; cc; cc = cc.nextSibling) {
          if (cc.nodeType === 1 && (cc as Element).localName === 'repeatingSection') return true;
        }
      }
      return false;
    };
    const isItem = (sdt: Element): boolean => {
      for (let c = sdt.firstChild; c; c = c.nextSibling) {
        if (c.nodeType !== 1 || (c as Element).localName !== 'sdtPr') continue;
        for (let cc = c.firstChild; cc; cc = cc.nextSibling) {
          if (cc.nodeType === 1 && (cc as Element).localName === 'repeatingSectionItem') return true;
        }
      }
      return false;
    };

    const inspectTableSections = (xml: string): { outers: { id: string; items: string[]; trackedDel: boolean; trackedIns: boolean }[]; trackedDelItems: string[]; trackedInsItems: string[] } => {
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const table = doc.getElementsByTagNameNS(W, 'tbl').item(0)!;
      const outers: { id: string; items: string[]; trackedDel: boolean; trackedIns: boolean }[] = [];
      const trackedDelItems: string[] = [];
      const trackedInsItems: string[] = [];
      const activeDel = new Set<string>();
      const activeIns = new Set<string>();
      const walk = (node: Element, curOuter: { id: string; items: string[]; trackedDel: boolean; trackedIns: boolean } | null) => {
        for (let c = node.firstChild; c; c = c.nextSibling) {
          if (c.nodeType !== 1) continue;
          const el = c as Element;
          const ln = el.localName;
          const rid = el.getAttributeNS(W, 'id') || el.getAttribute('w:id') || '';
          if (ln === 'customXmlDelRangeStart' || ln === 'customXmlMoveFromRangeStart') {
            activeDel.add(rid);
            continue;
          }
          if (ln === 'customXmlDelRangeEnd' || ln === 'customXmlMoveFromRangeEnd') {
            activeDel.delete(rid);
            continue;
          }
          if (ln === 'customXmlInsRangeStart' || ln === 'customXmlMoveToRangeStart') {
            activeIns.add(rid);
            continue;
          }
          if (ln === 'customXmlInsRangeEnd' || ln === 'customXmlMoveToRangeEnd') {
            activeIns.delete(rid);
            continue;
          }
          if (ln === 'sdt') {
            const id = getId(el);
            if (isOuterSection(el)) {
              const entry = { id, items: [] as string[], trackedDel: activeDel.size > 0, trackedIns: activeIns.size > 0 };
              outers.push(entry);
              walk(el, entry);
            } else if (isItem(el)) {
              if (curOuter) curOuter.items.push(id);
              if (activeDel.size > 0) trackedDelItems.push(id);
              if (activeIns.size > 0) trackedInsItems.push(id);
              walk(el, curOuter);
            } else {
              walk(el, curOuter);
            }
          } else {
            walk(el, curOuter);
          }
        }
      };
      walk(table as unknown as Element, null);
      return { outers, trackedDelItems, trackedInsItems };
    };

    const rejectAllXml = (xml: string): string => {
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      const activeIns = new Set<string>();
      const insSdts: Element[] = [];
      const walkCollect = (el: Element) => {
        for (let c = el.firstChild; c; c = c.nextSibling) {
          if (c.nodeType !== 1) continue;
          const ce = c as Element;
          const ln = ce.localName;
          const id = ce.getAttributeNS(W, 'id') || ce.getAttribute('w:id') || '';
          if (ln === 'customXmlInsRangeStart' || ln === 'customXmlMoveToRangeStart') activeIns.add(id);
          else if (ln === 'customXmlInsRangeEnd' || ln === 'customXmlMoveToRangeEnd') activeIns.delete(id);
          else if (ln === 'sdt' && activeIns.size > 0) insSdts.push(ce);
          walkCollect(ce);
        }
      };
      walkCollect(doc.documentElement as unknown as Element);
      const walkClean = (el: Element) => {
        for (let c = el.firstChild; c; ) {
          const next = c.nextSibling;
          if (c.nodeType === 1) {
            const ce = c as Element;
            const ln = ce.localName;
            if (ln === 'tr') {
              const trPr = ce.getElementsByTagNameNS(W, 'trPr').item(0);
              if (trPr && trPr.getElementsByTagNameNS(W, 'ins').length > 0) {
                el.removeChild(ce);
                c = next;
                continue;
              }
            }
            if (ln === 'ins' || ln === 'moveTo' || (ln && /customXml.*Range(Start|End)$/.test(ln))) {
              el.removeChild(ce);
              c = next;
              continue;
            }
            if (ln === 'del' || ln === 'moveFrom') {
              walkClean(ce);
              while (ce.firstChild) el.insertBefore(ce.firstChild, ce);
              el.removeChild(ce);
              c = next;
              continue;
            }
            walkClean(ce);
          }
          c = next;
        }
      };
      for (const s of insSdts.reverse()) {
        if (s.parentNode) s.parentNode.removeChild(s);
      }
      walkClean(doc.documentElement as unknown as Element);
      return doc.documentElement!.toString();
    };

    const three = section('100', item('101', 'Row 1', 'Alpha') + item('102', 'Row 2', 'Beta') + item('103', 'Row 3', 'Gamma'));

    // (a) Deleted middle row (102)
    {
      const orig = await word(tbl(three));
      const mod = await word(tbl(section('100', item('101', 'Row 1', 'Alpha') + item('103', 'Row 3', 'Gamma'))));
      const { output, docXml } = await verifyBoth(orig, mod);
      const red = inspectTableSections(docXml);
      expect(red.outers).toEqual([{ id: '100', items: ['101', '102', '103'], trackedDel: false, trackedIns: false }]);
      expect(red.trackedDelItems).toEqual(['102']);
      expect(red.trackedInsItems).toEqual([]);
      const accFiles = await unzip(await acceptTrackedChanges(output));
      const acc = inspectTableSections(decoder.decode(accFiles.get('word/document.xml')!));
      expect(acc.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '103'] }]);
      const rej = inspectTableSections(rejectAllXml(docXml));
      expect(rej.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '102', '103'] }]);
    }

    // (b) Deleted first row (101)
    {
      const orig = await word(tbl(three));
      const mod = await word(tbl(section('100', item('102', 'Row 2', 'Beta') + item('103', 'Row 3', 'Gamma'))));
      const { output, docXml } = await verifyBoth(orig, mod);
      const red = inspectTableSections(docXml);
      expect(red.outers).toEqual([{ id: '100', items: ['101', '102', '103'], trackedDel: false, trackedIns: false }]);
      expect(red.trackedDelItems).toEqual(['101']);
      const accFiles = await unzip(await acceptTrackedChanges(output));
      const acc = inspectTableSections(decoder.decode(accFiles.get('word/document.xml')!));
      expect(acc.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['102', '103'] }]);
      const rej = inspectTableSections(rejectAllXml(docXml));
      expect(rej.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '102', '103'] }]);
    }

    // (c) Deleted last row (103)
    {
      const orig = await word(tbl(three));
      const mod = await word(tbl(section('100', item('101', 'Row 1', 'Alpha') + item('102', 'Row 2', 'Beta'))));
      const { output, docXml } = await verifyBoth(orig, mod);
      const red = inspectTableSections(docXml);
      expect(red.outers).toEqual([{ id: '100', items: ['101', '102', '103'], trackedDel: false, trackedIns: false }]);
      expect(red.trackedDelItems).toEqual(['103']);
      const accFiles = await unzip(await acceptTrackedChanges(output));
      const acc = inspectTableSections(decoder.decode(accFiles.get('word/document.xml')!));
      expect(acc.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '102'] }]);
      const rej = inspectTableSections(rejectAllXml(docXml));
      expect(rej.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '102', '103'] }]);
    }

    // (d) Added middle row (102)
    {
      const orig = await word(tbl(section('100', item('101', 'Row 1', 'Alpha') + item('103', 'Row 3', 'Gamma'))));
      const mod = await word(tbl(three));
      const { output, docXml } = await verifyBoth(orig, mod);
      const red = inspectTableSections(docXml);
      expect(red.outers).toEqual([{ id: '100', items: ['101', '102', '103'], trackedDel: false, trackedIns: false }]);
      expect(red.trackedInsItems).toEqual(['102']);
      const accFiles = await unzip(await acceptTrackedChanges(output));
      const acc = inspectTableSections(decoder.decode(accFiles.get('word/document.xml')!));
      expect(acc.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '102', '103'] }]);
      const rej = inspectTableSections(rejectAllXml(docXml));
      expect(rej.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([{ id: '100', items: ['101', '103'] }]);
    }

    // (e) Two separate repeating sections in one table (sharing the same tag) must NOT be merged.
    {
      const orig = await word(
        tbl(
          section('100', item('101', 'A1', 'One') + item('102', 'A2', 'Two'), 'repeat') +
            section('200', item('201', 'B1', 'Three') + item('202', 'B2', 'Four'), 'repeat'),
        ),
      );
      const mod = await word(
        tbl(
          section('100', item('101', 'A1', 'One'), 'repeat') +
            section('200', item('201', 'B1', 'Three') + item('202', 'B2', 'Four'), 'repeat'),
        ),
      );
      const { output, docXml } = await verifyBoth(orig, mod);
      const red = inspectTableSections(docXml);
      expect(red.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([
        { id: '100', items: ['101', '102'] },
        { id: '200', items: ['201', '202'] },
      ]);
      expect(red.trackedDelItems).toEqual(['102']);
      const accFiles = await unzip(await acceptTrackedChanges(output));
      const acc = inspectTableSections(decoder.decode(accFiles.get('word/document.xml')!));
      expect(acc.outers.map((o) => ({ id: o.id, items: o.items }))).toEqual([
        { id: '100', items: ['101'] },
        { id: '200', items: ['201', '202'] },
      ]);
    }
  });

  it('omits break-change labels inside hidden separator and continuation notes in static redlines', async () => {
    const orig = await word(p(r('Contract body')));
    const mod = await word(p(r('Contract body')), {
      files: {
        'word/footnotes.xml': notesXml(
          'footnotes',
          `<w:footnote w:type="separator" w:id="-1">${p('<w:r><w:separator/></w:r>')}</w:footnote>` +
            `<w:footnote w:type="continuationSeparator" w:id="0">${p('<w:r><w:continuationSeparator/></w:r>')}</w:footnote>` +
            `<w:footnote w:type="continuationNotice" w:id="1">${p('')}</w:footnote>`,
        ),
        'word/endnotes.xml': notesXml(
          'endnotes',
          `<w:endnote w:type="separator" w:id="-1">${p('<w:r><w:separator/></w:r>')}</w:endnote>` +
            `<w:endnote w:type="continuationSeparator" w:id="0">${p('<w:r><w:continuationSeparator/></w:r>')}</w:endnote>`,
        ),
      },
      relationships:
        `<Relationship Id="rId96" Type="${FOOTNOTES_REL}" Target="footnotes.xml"/>` +
        `<Relationship Id="rId95" Type="${ENDNOTES_REL}" Target="endnotes.xml"/>`,
      overrides:
        `<Override PartName="/word/footnotes.xml" ContentType="${FOOTNOTES_CT}"/>` +
        `<Override PartName="/word/endnotes.xml" ContentType="${ENDNOTES_CT}"/>`,
    });

    const assertNoHiddenBreakLabels = async (a: Uint8Array, b: Uint8Array) => {
      const { files } = await verifyBoth(a, b);
      const made = await makeStaticRedline(
        compare_docx(a, b, JSON.stringify({ date: '2026-12-28T08:00:00Z' })),
        a,
        COVER,
      );
      const staticFiles = await unzip(made.docx);
      for (const part of ['word/footnotes.xml', 'word/endnotes.xml']) {
        const stXml = decoder.decode(staticFiles.get(part)!);
        const stDoc = new DOMParser().parseFromString(stXml, 'application/xml');
        const tag = part.includes('footnotes') ? 'footnote' : 'endnote';
        const notes = stDoc.getElementsByTagNameNS(W, tag);
        for (let i = 0; i < notes.length; i++) {
          const n = notes.item(i)!;
          const ty = n.getAttributeNS(W, 'type') || n.getAttribute('w:type') || '';
          if (ty === 'separator' || ty === 'continuationSeparator' || ty === 'continuationNotice') {
            expect(n.textContent ?? '', `${part} ${ty} must not contain break-change label`).not.toMatch(/break (?:added|removed)/i);
          }
        }
        // Tracked-changes file must stay untouched (paragraph-mark / note changes still recorded).
        const trackedXml = decoder.decode(files.get(part)!);
        expect(trackedXml, `${part} tracked file keeps tracked markup`).toMatch(/<w:(?:ins|del|pPrChange)\b/);
      }
    };

    await assertNoHiddenBreakLabels(orig, mod);
    await assertNoHiddenBreakLabels(mod, orig);
  });
});

