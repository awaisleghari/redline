/**
 * Hard cases for the Rust Word engine (crates/redline-docx-core), found by running it against about 1,700 comparisons
 * of real and generated Word files on 23 December 2026. Each is the smallest document that shows the problem.
 *
 * Place in tests/unit/. Run:             npx vitest run tests/unit/docx-core-hard-cases.test.ts
 * Same cases on the live .NET engine:    HARD_CASES_ENGINE=docxodus npx vitest run tests/unit/docx-core-hard-cases.test.ts
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { initialize } from 'docxodus/core';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip, zip } from '../../src/common/zip';
import initWasm, { compare_docx } from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { buildPair, pairById } from '../fixtures/pairs';

const LIVE = process.env.HARD_CASES_ENGINE === 'docxodus';
const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '23 December 2026 at 00:00 (UTC+00:00)' };
const RELS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NAMESPACES = {
  r: RELS,
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
};
const decoder = new TextDecoder();
const encoder = new TextEncoder();
let base: Uint8Array;

beforeAll(async () => {
  base = (await buildPair(pairById('one-word-change'))).original;
  if (LIVE) await initialize();
  else await initWasm({ module_or_path: readFileSync(join(process.cwd(), 'src/producer/docx-wasm/docx_compare_wasm_bg.wasm')) });
});

// ---------- small builders ----------

const p = (text: string, settings = '', look = ''): string =>
  `<w:p>${settings && `<w:pPr>${settings}</w:pPr>`}<w:r>${look && `<w:rPr>${look}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
const row = (...cells: string[]): string => `<w:tr>${cells.map(cell).join('')}</w:tr>`;
const table = (columns: number, ...rows: string[]): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>${rows.join('')}</w:tbl>`;
const control = (inner: string): string => `<w:sdt><w:sdtPr><w:alias w:val="Party"/><w:id w:val="123"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
const fieldMark = (type: 'begin' | 'separate' | 'end'): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const section = (header = '', landscape = false): string =>
  `<w:sectPr>${header && `<w:headerReference w:type="default" r:id="${header}"/>`}<w:pgSz ${landscape ? 'w:w="16838" w:h="11906" w:orient="landscape"' : 'w:w="11906" w:h="16838"'}/>` +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';
const clauses = (from: number, to: number): string =>
  Array.from({ length: to - from + 1 }, (_, i) => p(`Clause ${from + i}. The Supplier shall deliver item ${from + i} within ${from + i + 10} Business Days.`)).join('');

interface Extras { files?: Record<string, string | Uint8Array>; relationships?: string; overrides?: string }

/** A Word file with this body. The last section is added unless the body brings its own. */
async function word(body: string, extras: Extras = {}): Promise<Uint8Array> {
  const files = await unzip(base);
  let xml = decoder.decode(files.get('word/document.xml')!);
  const last = body.endsWith('</w:sectPr>') ? '' : section();
  xml = xml.replace(/<w:body>[\s\S]*<\/w:body>/, () => `<w:body>${body}${last}</w:body>`);
  for (const [prefix, uri] of Object.entries(NAMESPACES)) if (!xml.includes(`xmlns:${prefix}=`)) xml = xml.replace('<w:document ', `<w:document xmlns:${prefix}="${uri}" `);
  files.set('word/document.xml', encoder.encode(xml));
  for (const [name, content] of Object.entries(extras.files ?? {})) files.set(name, typeof content === 'string' ? encoder.encode(content) : content);
  const amend = (name: string, change: (text: string) => string): void => void files.set(name, encoder.encode(change(decoder.decode(files.get(name)!))));
  if (extras.relationships) amend('word/_rels/document.xml.rels', (text) => text.replace('</Relationships>', `${extras.relationships}</Relationships>`));
  if (extras.overrides) amend('[Content_Types].xml', (text) => text.replace('</Types>', `${extras.overrides}</Types>`));
  return zip(files);
}

interface Outcome { xml: string; files: Map<string, Uint8Array>; everywhere: string }

/** Compare, require well-formed parts and both Checker gates, and hand back the output. */
async function redline(original: Uint8Array, modified: Uint8Array): Promise<Outcome> {
  const output = LIVE ? await produceTrackedChanges(original, modified) : compare_docx(original, modified, JSON.stringify({ date: '2026-12-23T00:00:00Z' }));
  const files = await unzip(output);
  for (const [name, bytes] of files) {
    if (!/^word\/[^/]+\.xml$/.test(name)) continue;
    expect(() => new DOMParser({ onError: (level, message) => { if (level !== 'warning') throw new Error(message); } }).parseFromString(decoder.decode(bytes), 'application/xml'), `${name} is well formed`).not.toThrow();
  }
  const tracked = await checkTrackedChanges({ original, modified, output });
  expect(tracked.checks.filter((check) => !check.passed), 'tracked changes').toEqual([]);
  const made = await makeStaticRedline(output, original, COVER);
  const fixed = await checkStaticRedline({ original, modified, output: made.docx, ...COVER });
  expect(fixed.checks.filter((check) => !check.passed), 'static redline').toEqual([]);
  const everywhere = [...files].filter(([name]) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(name)).map(([, bytes]) => decoder.decode(bytes)).join('');
  return { xml: decoder.decode(files.get('word/document.xml')!), files, everywhere };
}

const MARK = /<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange) /g;
const marks = (xml: string): string[] => Array.from(xml.matchAll(MARK), (match) => match[1]!);
const moved = (xml: string): boolean => marks(xml).includes('moveFrom') && marks(xml).includes('moveTo');

// ---------- a document compared with itself ----------

describe('a document compared with itself comes back whole and unmarked', () => {
  const unchanged = async (body: string): Promise<Outcome> => {
    const file = await word(body);
    const result = await redline(file, file);
    expect(marks(result.everywhere)).toEqual([]);
    return result;
  };

  it('a table cell inside a content control', async () => {
    const { xml } = await unchanged(p('Fees') + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid><w:tr>${cell('Cap')}${control(cell('$5,000,000'))}</w:tr></w:tbl>` + p('End'));
    expect(xml).toContain('$5,000,000');
  });

  it('a space at the end of a run that does not say it is kept', async () => {
    await unchanged('<w:p><w:r><w:t>Fee </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>due</w:t></w:r></w:p>');
  });

  it('a table of contents whose entries are links', async () => {
    const entry = (text: string, bookmark: string): string => `<w:hyperlink w:anchor="${bookmark}"><w:r><w:t>${text}</w:t></w:r></w:hyperlink>`;
    const start = `${fieldMark('begin')}<w:r><w:instrText xml:space="preserve"> TOC \\h </w:instrText></w:r>${fieldMark('separate')}`;
    const { xml } = await unchanged(`<w:p>${start}${entry('1. Definitions', '_Toc1')}</w:p><w:p>${entry('2. Payment', '_Toc2')}</w:p><w:p>${fieldMark('end')}</w:p>` + p('Text'));
    expect(xml.match(/<w:hyperlink /g)).toHaveLength(2);
  });
});

// ---------- changes that must be shown ----------

describe('a real change is shown', () => {
  it('a picture swapped for another one', async () => {
    const image = (last: number): Uint8Array => {
      const bytes = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
      bytes[bytes.length - 20] = last;
      return new Uint8Array(bytes);
    };
    const drawing =
      '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="900000" cy="900000"/><wp:docPr id="1" name="Picture 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="plan.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId901"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
    const plan = (last: number) => word(p('Site plan:') + drawing + p('End'), { files: { 'word/media/plan.png': image(last) }, relationships: `<Relationship Id="rId901" Type="${RELS}/image" Target="media/plan.png"/>` });
    const { xml } = await redline(await plan(1), await plan(77));
    expect(marks(xml)).toEqual(expect.arrayContaining(['ins', 'del']));
  });

  const HEADER = {
    files: { 'word/header9.xml': `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p('PRIVILEGED AND CONFIDENTIAL')}</w:hdr>` },
    relationships: `<Relationship Id="rId950" Type="${RELS}/header" Target="header9.xml"/>`,
    overrides: '<Override PartName="/word/header9.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  };
  it('a header that was removed', async () => {
    const { everywhere } = await redline(await word(p('Body.') + section('rId950'), HEADER), await word(p('Body.') + section()));
    expect(everywhere).toMatch(/<w:delText[^>]*>[^<]*PRIVILEGED/);
  });

  it('a hyphen that became a non-breaking hyphen', async () => {
    const { xml } = await redline(await word(p('non-exclusive')), await word('<w:p><w:r><w:t>non</w:t></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:t>exclusive</w:t></w:r></w:p>'));
    expect(marks(xml)).toEqual(expect.arrayContaining(['ins', 'del']));
  });

  it('a section break that was removed', async () => {
    const { xml } = await redline(await word(p('Part one.', section()) + p('Part two.')), await word(p('Part one.') + p('Part two.')));
    expect(marks(xml)).not.toEqual([]);
  });

  it('a page turned from landscape to portrait', async () => {
    const { xml } = await redline(await word(p('Schedule.') + section('', true)), await word(p('Schedule.') + section()));
    expect(marks(xml)).toContain('sectPrChange');
  });

  it.each([
    ['superscript removed, so that 10 to the 6th reads 106', '<w:vertAlign w:val="superscript"/>', ''],
    ['text colour', '<w:color w:val="FF0000"/>', ''],
    ['highlighting', '', '<w:highlight w:val="yellow"/>'],
    ['size, 11 point to 6 point', '<w:sz w:val="22"/>', '<w:sz w:val="12"/>'],
  ])('formatting: %s', async (_name, before, after) => {
    const line = (look: string): string => `<w:p><w:r><w:t>10</w:t></w:r><w:r>${look && `<w:rPr>${look}</w:rPr>`}<w:t>6</w:t></w:r></w:p>`;
    const { xml } = await redline(await word(line(before)), await word(line(after)));
    expect(marks(xml)).toContain('rPrChange');
  });
});

// ---------- the output is a sound Word file that has kept everything ----------

describe('nothing is lost or broken on the way', () => {
  it('a paragraph deleted from a Word file, when the other file came from a program that does not use Word 2010 markup', async () => {
    const swap = async (file: Uint8Array, change: (xml: string) => string): Promise<Uint8Array> => {
      const files = await unzip(file);
      files.set('word/document.xml', encoder.encode(change(decoder.decode(files.get('word/document.xml')!))));
      return zip(files);
    };
    const plain = (xml: string): string => xml.replace(/ xmlns:w14="[^"]*"/, '').replace(/ mc:Ignorable="[^"]*"/, '');
    const original = await swap(await word('<w:p w14:paraId="1A2B3C4D"><w:r><w:t>An old clause.</w:t></w:r></w:p>' + p('Kept.')), (xml) => plain(xml).replace('<w:document ', '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '));
    await redline(original, await swap(await word(p('Kept.')), plain));
  });

  it('a deleted link to a web address written without http', async () => {
    const link = '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rId970"><w:r><w:t>our terms</w:t></w:r></w:hyperlink></w:p>';
    const { files } = await redline(await word(link, { relationships: `<Relationship Id="rId970" Type="${RELS}/hyperlink" Target="www.example.com/terms" TargetMode="External"/>` }), await word(p('See ')));
    const entry = /<Relationship\b[^>]*example\.com[^>]*>/.exec(decoder.decode(files.get('word/_rels/document.xml.rels')!))?.[0];
    expect(entry).toContain('TargetMode="External"');
    expect(entry).toContain('Target="www.example.com/terms"');
  });

  it('a content control round an unchanged paragraph', async () => {
    const { xml } = await redline(await word(p('Before') + control(p('Acme Inc.')) + p('After')), await word(p('Before now') + control(p('Acme Inc.')) + p('After')));
    expect(xml).toMatch(/<w:alias w:val="Party" ?\/>/);
  });

  it('a bookmark that stands between paragraphs, which cross-references point to', async () => {
    const marked = '<w:bookmarkStart w:id="5" w:name="_Ref1"/>' + p('Clause 1 text') + '<w:bookmarkEnd w:id="5"/>';
    const { xml } = await redline(await word(p('Before') + marked + p('After')), await word(p('Before now') + marked + p('After')));
    expect(xml).toContain('w:name="_Ref1"');
  });
});

// ---------- a redline a lawyer would want to read ----------

describe('the redline reads the way a lawyer expects', () => {
  it('a clause replaced by an unrelated one is struck and replaced whole, not word by word', async () => {
    const { xml } = await redline(
      await word(p('Rent is payable monthly.') + p('The Tenant shall pay rent monthly in advance on the first day.') + p('Quiet enjoyment is granted to the Tenant for the Term.') + p('End.')),
      await word(p('Rent is payable monthly.') + p('Governing law is that of Ontario and the courts there have jurisdiction.') + p('Neither party may assign without consent, except to an affiliate.') + p('End.')),
    );
    expect(marks(xml).filter((mark) => mark === 'ins' || mark === 'del').length).toBeLessThanOrEqual(8);
  });

  const INDEMNITY = 'The Supplier shall indemnify the Customer against all losses arising from any breach of this Agreement.';
  it('a clause that moved, beside another that was edited, is shown as moved', async () => {
    const { xml } = await redline(await word(clauses(1, 3) + p(INDEMNITY) + p('Notices must be in writing.') + clauses(4, 8)), await word(clauses(1, 3) + p('Notices must be given by email.') + clauses(4, 8) + p(INDEMNITY)));
    expect(moved(xml)).toBe(true);
  });
  it('a clause that moved and had one word added is shown as moved, with the word marked', async () => {
    const { xml } = await redline(await word(clauses(1, 3) + p(INDEMNITY) + clauses(4, 8)), await word(clauses(1, 8) + p(INDEMNITY.replace('any breach', 'any material breach'))));
    expect(moved(xml)).toBe(true);
  });
  it('a table row that moved is shown as moved', async () => {
    const rows = [row('Alpha services', '100'), row('Beta services', '200'), row('Gamma services', '300'), row('Delta services', '400')];
    const { xml } = await redline(await word(p('T') + table(2, ...rows) + p('E')), await word(p('T') + table(2, ...rows.slice(1), rows[0]!) + p('E')));
    expect(moved(xml)).toBe(true);
  });
  it('a column added to a table leaves the other columns unmarked', async () => {
    const { xml } = await redline(await word(p('T') + table(2, row('Alpha', '100'), row('Beta', '200')) + p('E')), await word(p('T') + table(3, row('Alpha', '100', 'Q1'), row('Beta', '200', 'Q2')) + p('E')));
    expect(xml).not.toMatch(/<w:delText[^>]*>[^<]*(Alpha|Beta)/);
  });
});
