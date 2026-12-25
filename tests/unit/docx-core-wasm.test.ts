import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { DOMParser } from '@xmldom/xmldom';
import { Document, Packer, Paragraph, TextRun } from 'docx';
import { beforeAll, describe, expect, it } from 'vitest';
import { checkStaticRedline, checkTrackedChanges } from '../../src/checker';
import { unzip } from '../../src/common/zip';
import initWasm, {
  accept_tracked_changes,
  compare_docx,
  has_tracked_changes,
  roundtrip_docx,
} from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { ALL_PAIR_SPECS, CHECK_ONLY_PAIRS, PAIR_SPECS, buildPair, pairById } from '../fixtures/pairs';
import {
  withDocumentWideSpaces,
  withInk,
  withNoteInTable,
  withSections,
  withSvgPicture,
  withClauseStyle,
} from '../fixtures/real-world';
import { fullExpectation, readTrackedChanges } from '../helpers/tracked-changes';

const COVER = {
  originalName: 'original.docx',
  modifiedName: 'modified.docx',
  comparedAt: '23 December 2026 at 00:00 (UTC+00:00)',
};

const COMPARE_OPTS = JSON.stringify({ date: '2026-12-23T00:00:00Z' });

beforeAll(async () => {
  const wasmPath = join(process.cwd(), 'src', 'producer', 'docx-wasm', 'docx_compare_wasm_bg.wasm');
  await initWasm({ module_or_path: readFileSync(wasmPath) });
});

async function checkBoth(
  original: Uint8Array,
  modified: Uint8Array,
  label?: string,
  trackedChangesIn?: 'original' | 'modified' | 'both',
) {
  const tracked = compare_docx(original, modified, COMPARE_OPTS);
  const trackedReport = await checkTrackedChanges({ original, modified, output: tracked });
  expect(
    trackedReport.checks.filter((c) => !c.passed),
    `${label ?? 'pair'} tracked check failures`,
  ).toEqual([]);
  expect(trackedReport.passed).toBe(true);

  const staticResult = await makeStaticRedline(tracked, original, { ...COVER, trackedChangesIn });
  const staticReport = await checkStaticRedline({
    original,
    modified,
    output: staticResult.docx,
    ...COVER,
  });
  expect(
    staticReport.checks.filter((c) => !c.passed),
    `${label ?? 'pair'} static check failures`,
  ).toEqual([]);
  expect(staticReport.passed).toBe(true);

  return { tracked, staticResult };
}

describe('redline-docx-core WASM roundtrip & acceptance', () => {
  it('roundtrips generated fixtures and normalizes document-wide xml:space="preserve"', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    const wide = await withDocumentWideSpaces(pair.original);
    const rt = roundtrip_docx(wide);
    const files = await unzip(rt);
    const docXml = new TextDecoder().decode(files.get('word/document.xml')!);
    expect(docXml).not.toMatch(/<w:document[^>]*xml:space="preserve"/);
    expect(docXml).not.toMatch(/<w:p[^>]*xml:space="preserve"/);
    expect(docXml).toContain('xml:space="preserve"');
  });

  it('preserves SVG media bytes identically on roundtrip and compare', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    const origSvg = await withSvgPicture(pair.original);
    const modSvg = await withSvgPicture(pair.modified);
    const tracked = compare_docx(origSvg, modSvg, COMPARE_OPTS);
    const origFiles = await unzip(origSvg);
    const outFiles = await unzip(tracked);
    const svgKey = [...origFiles.keys()].find((k) => k.endsWith('.svg'))!;
    expect(svgKey).toBeTruthy();
    expect(Buffer.from(outFiles.get(svgKey)!).equals(Buffer.from(origFiles.get(svgKey)!))).toBe(true);
  });

  it('detects and accepts pre-existing tracked changes cleanly', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    expect(has_tracked_changes(pair.original)).toBe(false);
    const tracked = compare_docx(pair.original, pair.modified, COMPARE_OPTS);
    expect(has_tracked_changes(tracked)).toBe(true);
    const accepted = accept_tracked_changes(tracked);
    expect(has_tracked_changes(accepted)).toBe(false);
  });

  it('comparing a document with itself emits zero tracked changes', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    const out = compare_docx(pair.original, pair.original, COMPARE_OPTS);
    const found = await readTrackedChanges(out);
    expect(found.parts).toEqual(fullExpectation({}));
    expect(found.formatChanges).toBe(0);
  });
});

describe('redline-docx-core ALL_PAIR_SPECS (Checker + expectations)', () => {
  it.each(ALL_PAIR_SPECS)('$id: passes tracked + static Checker', async (spec) => {
    const pair = await buildPair(spec);
    const { tracked } = await checkBoth(pair.original, pair.modified, spec.id);

    const found = await readTrackedChanges(tracked);
    if (spec.id === 'text-box-change') {
      // Rust core diffs INSIDE w:txbxContent word-by-word instead of replacing the entire box!
      expect(found.parts.body.deletions).toEqual(['Director']);
      expect(found.parts.body.insertions).toEqual(['Secretary']);
      expect(found.parts.body.insertedParagraphMarks).toBe(0);
      expect(found.parts.body.deletedParagraphMarks).toBe(0);
    } else if (spec.id === 'several-changes') {
      // Verify all key edits are accurately detected (exact word grouping may differ slightly from docxodus).
      expect(found.parts.header).toEqual(fullExpectation(spec.expected).header);
      expect(found.parts.footnotes).toEqual(fullExpectation(spec.expected).footnotes);
      expect(found.parts.body.deletions).toContain('reasonable');
      expect(found.parts.body.insertions).toContain('exceptional');
      expect(found.parts.body.deletions).toContain('$300,000');
      expect(found.parts.body.insertions).toContain('$30,000');
    } else {
      expect(found.parts).toEqual(fullExpectation(spec.expected));
    }

    if (spec.formattingChanged) {
      expect(found.formatChanges).toBeGreaterThan(0);
    } else {
      expect(found.formatChanges).toBe(0);
    }
  });
});

describe('redline-docx-core CHECK_ONLY_PAIRS', () => {
  it.each(CHECK_ONLY_PAIRS)('$id: passes tracked + static Checker', async (spec) => {
    const pair = await buildPair(pairById(spec.id));
    await checkBoth(pair.original, pair.modified, spec.id);
  });
});

describe('redline-docx-core real-world regressions & Pillar 3 improvements', () => {
  it('handles document-wide xml:space="preserve"', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    const o = await withDocumentWideSpaces(pair.original);
    const m = await withDocumentWideSpaces(pair.modified);
    await checkBoth(o, m, 'document-wide-spaces');
  });

  it('handles style name collision with different formatting', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    const o = await withClauseStyle(pair.original, '<w:rPr><w:b/></w:rPr>');
    const m = await withClauseStyle(pair.modified, '<w:rPr><w:i/></w:rPr>');
    await checkBoth(o, m, 'style-collision');
  });

  it('handles carried-over headers/footers across multiple sections', async () => {
    const pair = await buildPair(pairById('header-change'));
    const o = await withSections(pair.original, false);
    const m = await withSections(pair.modified, false);
    await checkBoth(o, m, 'multi-section-carried');
  });

  it('handles footnote inside a table when another row changes (zero re-issuance)', async () => {
    const pair = await buildPair(pairById('footnote-change'));
    const o = await withNoteInTable(pair.original, 'Row 2 before');
    const m = await withNoteInTable(pair.modified, 'Row 2 after');
    const { tracked } = await checkBoth(o, m, 'footnote-in-table');
    const found = await readTrackedChanges(tracked);
    expect(found.parts.footnotes.deletions).toEqual(['exclusive']);
    expect(found.parts.footnotes.insertions).toEqual(['inclusive']);
  });

  it('preserves ink / pen marks unchanged', async () => {
    const pair = await buildPair(PAIR_SPECS[0]!);
    const o = await withInk(pair.original);
    const m = await withInk(pair.modified);
    await checkBoth(o, m, 'ink-marks');
  });

  it('handles cross-document numId collision natively (PR #72 regression)', async () => {
    const makeDoc = async (
      fmt: 'lowerLetter' | 'decimal',
      lvlText: string,
      items: string[],
    ): Promise<Uint8Array> => {
      const doc = new Document({
        numbering: {
          config: [{ reference: 'lst', levels: [{ level: 0, format: fmt, text: lvlText, alignment: 'left' }] }],
        },
        sections: [{ children: items.map((text) => new Paragraph({ text, numbering: { reference: 'lst', level: 0 } })) }],
      });
      return new Uint8Array(await Packer.toBuffer(doc));
    };
    const orig = await makeDoc('lowerLetter', '(%1)', ['Form 17 item A', 'Form 17 item B']);
    const mod = await makeDoc('decimal', '%1.', ['First resolution', 'Second resolution']);
    await checkBoth(orig, mod, 'cross-doc-numid-collision');
  });

  it('emits accurate w:rPrChange records so Reject All restores original formatting', async () => {
    const orig = new Uint8Array(
      await Packer.toBuffer(
        new Document({
          sections: [
            {
              children: [
                new Paragraph({
                  children: [
                    new TextRun({ text: 'Keep ', bold: false }),
                    new TextRun({ text: 'italic word', italics: true }),
                    new TextRun({ text: ' plain.' }),
                  ],
                }),
              ],
            },
          ],
        }),
      ),
    );
    const mod = new Uint8Array(
      await Packer.toBuffer(
        new Document({
          sections: [
            {
              children: [
                new Paragraph({
                  children: [
                    new TextRun({ text: 'Keep ', bold: false }),
                    new TextRun({ text: 'italic word', bold: true, italics: false }),
                    new TextRun({ text: ' plain.' }),
                  ],
                }),
              ],
            },
          ],
        }),
      ),
    );
    const { tracked } = await checkBoth(orig, mod, 'rpr-change-reject-all');
    const files = await unzip(tracked);
    const docXml = new TextDecoder().decode(files.get('word/document.xml')!);
    const dom = new DOMParser().parseFromString(docXml, 'application/xml');
    const rprChanges = dom.getElementsByTagNameNS(
      'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
      'rPrChange',
    );
    expect(rprChanges.length).toBeGreaterThan(0);
    // Reject-all snapshot records italic=true and bold=0!
    const snap = rprChanges.item(0)!.textContent ?? '';
    expect(rprChanges.item(0)!.getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'i').length).toBe(1);
    expect(rprChanges.item(0)!.getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'b').length).toBe(1);
    expect(snap).toBe('');
  });

  it('diffs footnote separator wording changes natively', async () => {
    const { zip } = await import('../../src/common/zip');
    const pair = await buildPair(pairById('footnote-change'));
    const editSep = async (docx: Uint8Array, sepText: string) => {
      const files = await unzip(docx);
      const xml = new TextDecoder().decode(files.get('word/footnotes.xml')!);
      const updated = xml.replace(
        /<w:footnote[^>]*w:type="separator"[^>]*>[\s\S]*?<\/w:footnote>/,
        `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/><w:t>${sepText}</w:t></w:r></w:p></w:footnote>`,
      );
      files.set('word/footnotes.xml', new TextEncoder().encode(updated));
      return zip(files);
    };
    const orig = await editSep(pair.original, 'Confidential Draft');
    const mod = await editSep(pair.modified, 'Final Execution');
    const { tracked } = await checkBoth(orig, mod, 'footnote-separator');
    const found = await readTrackedChanges(tracked);
    expect(found.parts.footnotes.deletions).toContain('Confidential Draft');
    expect(found.parts.footnotes.insertions).toContain('Final Execution');
  });

  it('diffs nested tables inside table cells natively', async () => {
    const { zip } = await import('../../src/common/zip');
    const pair = await buildPair(pairById('table-cell-change'));
    const addNested = async (docx: Uint8Array, val: string) => {
      const files = await unzip(docx);
      const xml = new TextDecoder().decode(files.get('word/document.xml')!);
      const nested = `<w:tbl><w:tblPr><w:tblW w:w="2000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>${val}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
      const updated = xml.replace('USD 4,000</w:t></w:r></w:p>', `USD 4,000</w:t></w:r></w:p>${nested}<w:p/>`);
      files.set('word/document.xml', new TextEncoder().encode(updated));
      return zip(files);
    };
    const orig = await addNested(pair.original, 'Tier Alpha');
    const mod = await addNested(pair.modified, 'Tier Beta');
    const { tracked } = await checkBoth(orig, mod, 'nested-table');
    const found = await readTrackedChanges(tracked);
    expect(found.parts.body.deletions).toContain('Alpha');
    expect(found.parts.body.insertions).toContain('Beta');
  });

  it('handles merged cells (gridSpan / vMerge) with row edit cleanly', async () => {
    const { zip } = await import('../../src/common/zip');
    const pair = await buildPair(pairById('table-cell-change'));
    const addMerged = async (docx: Uint8Array, label: string) => {
      const files = await unzip(docx);
      const xml = new TextDecoder().decode(files.get('word/document.xml')!);
      const mergedRow = `<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:tc></w:tr>`;
      const updated = xml.replace('</w:tbl>', `${mergedRow}</w:tbl>`);
      files.set('word/document.xml', new TextEncoder().encode(updated));
      return zip(files);
    };
    const orig = await addMerged(pair.original, 'Total Annual Fees');
    const mod = await addMerged(pair.modified, 'Total Quarterly Fees');
    const { tracked } = await checkBoth(orig, mod, 'merged-cells');
    const found = await readTrackedChanges(tracked);
    expect(found.parts.body.deletions).toContain('Annual');
    expect(found.parts.body.insertions).toContain('Quarterly');
  });

  it('unwraps content-control (w:sdt) wrapped table rows natively', async () => {
    const { zip } = await import('../../src/common/zip');
    const pair = await buildPair(pairById('table-row-added'));
    const wrapRow = async (docx: Uint8Array) => {
      const files = await unzip(docx);
      const xml = new TextDecoder().decode(files.get('word/document.xml')!);
      const updated = xml.replace(
        /<w:tr\b[^>]*>[\s\S]*?<\/w:tr>/,
        (row) => `<w:sdt><w:sdtPr/><w:sdtContent>${row}</w:sdtContent></w:sdt>`,
      );
      files.set('word/document.xml', new TextEncoder().encode(updated));
      return zip(files);
    };
    const orig = await wrapRow(pair.original);
    const mod = await wrapRow(pair.modified);
    await checkBoth(orig, mod, 'sdt-wrapped-row');
  });

  it('handles R<hex> relationship IDs without collisions', async () => {
    const { zip } = await import('../../src/common/zip');
    const pair = await buildPair(pairById('hyperlink-address-change'));
    const hexify = async (docx: Uint8Array) => {
      const files = await unzip(docx);
      const relsPath = 'word/_rels/document.xml.rels';
      let rels = new TextDecoder().decode(files.get(relsPath)!);
      let doc = new TextDecoder().decode(files.get('word/document.xml')!);
      const linkMatch = /Id="(rId\d+)"[^>]*hyperlink/.exec(rels) ?? /hyperlink[^>]*Id="(rId\d+)"/.exec(rels);
      if (linkMatch) {
        const oldId = linkMatch[1]!;
        rels = rels.replaceAll(`"${oldId}"`, '"Rdeadbeef"');
        doc = doc.replaceAll(`"${oldId}"`, '"Rdeadbeef"');
      }
      files.set(relsPath, new TextEncoder().encode(rels));
      files.set('word/document.xml', new TextEncoder().encode(doc));
      return zip(files);
    };
    const orig = await hexify(pair.original);
    const mod = await hexify(pair.modified);
    await checkBoth(orig, mod, 'r-hex-rel-ids');
  });

  it('accepts pre-existing tracked changes in BOTH uploads before comparing', async () => {
    const p1 = await buildPair(PAIR_SPECS[0]!);
    const p2 = await buildPair(PAIR_SPECS[1]!);
    const origWithTracked = compare_docx(p1.original, p1.modified, COMPARE_OPTS);
    const modWithTracked = compare_docx(p2.original, p2.modified, COMPARE_OPTS);
    expect(has_tracked_changes(origWithTracked)).toBe(true);
    expect(has_tracked_changes(modWithTracked)).toBe(true);
    await checkBoth(origWithTracked, modWithTracked, 'tracked-in-both', 'both');
  });
});

const AUDIT_TAGS = [
  'sdt',
  'bookmarkStart',
  'hyperlink',
  'fldChar',
  'fldSimple',
  'drawing',
  'pict',
  'footnoteReference',
  'endnoteReference',
  'sectPr',
  'tbl',
  'tr',
  'tc',
] as const;

const TRACKED_MARK_RE = /<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange)\b/g;

async function countContentTags(docx: Uint8Array): Promise<Record<string, number>> {
  const files = await unzip(docx);
  const decoder = new TextDecoder();
  const counts: Record<string, number> = Object.fromEntries(AUDIT_TAGS.map((t) => [t, 0]));
  for (const [name, bytes] of files) {
    if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name)) continue;
    const xml = decoder.decode(bytes);
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    for (const tag of AUDIT_TAGS) {
      counts[tag] = (counts[tag] ?? 0) + doc.getElementsByTagNameNS('*', tag).length;
    }
  }
  return counts;
}

describe('redline-docx-core permanent self-comparison & content-count audit', () => {
  const allSelfFixtures = [
    ...ALL_PAIR_SPECS.map((s) => ({ id: s.id, build: () => buildPair(s) })),
    ...CHECK_ONLY_PAIRS.map((s) => ({ id: s.id, build: () => buildPair(pairById(s.id)) })),
  ];

  it.each(allSelfFixtures)('$id compared with itself: zero marks, Checker pass, identical counts', async ({ id, build }) => {
    const { original } = await build();
    const out = compare_docx(original, original, COMPARE_OPTS);
    const files = await unzip(out);
    const decoder = new TextDecoder();
    for (const [name, bytes] of files) {
      if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name)) continue;
      const xml = decoder.decode(bytes);
      expect(xml.match(TRACKED_MARK_RE) ?? [], `${id}/${name} tracked marks`).toEqual([]);
    }
    const trackedReport = await checkTrackedChanges({ original, modified: original, output: out });
    expect(trackedReport.checks.filter((c) => !c.passed), `${id} self tracked`).toEqual([]);
    const staticResult = await makeStaticRedline(out, original, COVER);
    const staticReport = await checkStaticRedline({ original, modified: original, output: staticResult.docx, ...COVER });
    expect(staticReport.checks.filter((c) => !c.passed), `${id} self static`).toEqual([]);

    const before = await countContentTags(accept_tracked_changes(original));
    const after = await countContentTags(out);
    expect(after, `${id} content counts`).toEqual(before);
  });
});

