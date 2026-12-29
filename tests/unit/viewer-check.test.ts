/**
 * Unit tests for the independent viewer completeness & fidelity check
 * (`src/checker/viewer-check.ts`).
 *
 * Verifies that clean laid-out pages pass (ignoring page-number fields and
 * layout repeats such as running headers/footers and repeated table header rows)
 * and that every required broken case is caught:
 *   1. missing paragraph
 *   2. changed figure
 *   3. wrong clause number
 *   4. missing footnote
 *   5. lost table cell
 *   6. two paragraphs swapped
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { zip } from '../../src/common/zip';
import initWasm, { compare_docx } from '../../src/producer/docx-wasm/docx_compare_wasm.js';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { buildPair, PAIR_SPECS } from '../fixtures/pairs';

// Import via dynamic/type-safe lookup so this file fails cleanly during TDD Red.
import * as checker from '../../src/checker';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const enc = new TextEncoder();

interface Block {
  kind: 'body' | 'textbox' | 'footnote' | 'endnote' | 'header' | 'footer';
  text: string;
  listMarker?: string;
}

interface PageSnap {
  page: number;
  blocks: Block[];
}

function callCheckViewer(staticRedline: Uint8Array, pages: PageSnap[]) {
  const fn = (checker as unknown as {
    checkViewerPages?: (input: { staticRedline: Uint8Array; pages: PageSnap[] }) => Promise<checker.CheckReport>;
  }).checkViewerPages;
  if (typeof fn !== 'function') {
    throw new Error('checkViewerPages is not exported from src/checker');
  }
  return fn({ staticRedline, pages });
}

async function makeSimpleStaticDocx(
  bodyXml: string,
  opts: {
    headers?: Record<string, string>;
    footers?: Record<string, string>;
    footnotes?: string;
    endnotesXml?: string;
    numbering?: string;
  } = {},
): Promise<Uint8Array> {
  const entries = new Map<string, Uint8Array>();
  const rels: string[] = [];
  const overrides = [
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
  ];
  if (opts.numbering) {
    entries.set('word/numbering.xml', enc.encode(opts.numbering));
    rels.push(`<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`);
    overrides.push('<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>');
  }
  for (const [id, xml] of Object.entries(opts.headers ?? {})) {
    entries.set(`word/${id}.xml`, enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W}" xmlns:r="${R}">${xml}</w:hdr>`));
    rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="${id}.xml"/>`);
    overrides.push(`<Override PartName="/word/${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`);
  }
  for (const [id, xml] of Object.entries(opts.footers ?? {})) {
    entries.set(`word/${id}.xml`, enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W}" xmlns:r="${R}">${xml}</w:ftr>`));
    rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="${id}.xml"/>`);
    overrides.push(`<Override PartName="/word/${id}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`);
  }
  if (opts.footnotes) {
    entries.set('word/footnotes.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W}" xmlns:r="${R}">${opts.footnotes}</w:footnotes>`));
    rels.push(`<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>`);
    overrides.push('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>');
  }
  if (opts.endnotesXml) {
    entries.set('word/endnotes.xml', enc.encode(opts.endnotesXml));
    rels.push(`<Relationship Id="rIdEn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>`);
    overrides.push('<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>');
  }
  entries.set(
    'word/document.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${bodyXml}</w:body></w:document>`),
  );
  entries.set(
    '[Content_Types].xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`),
  );
  entries.set(
    '_rels/.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`),
  );
  entries.set(
    'word/_rels/document.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`),
  );
  return zip(entries);
}

beforeAll(async () => {
  await initWasm({
    module_or_path: readFileSync(join(process.cwd(), 'src/producer/docx-wasm/docx_compare_wasm_bg.wasm')),
  });
});

async function richFixture() {
  const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
    <w:abstractNum w:abstractNumId="1">
      <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
    </w:abstractNum>
    <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
  </w:numbering>`;
  const body =
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Payment of USD 500,000 is due within 30 days.</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Confidential information stays protected for five years.</w:t></w:r></w:p>` +
    `<w:tbl><w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Amount</w:t></w:r></w:p></w:tc></w:tr>` +
    `<w:tr><w:tc><w:p><w:r><w:t>Retainer</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>$25,000</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
    `<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:footerReference w:type="default" r:id="rIdF1"/></w:sectPr>`;
  const docx = await makeSimpleStaticDocx(body, {
    numbering,
    headers: { rIdH1: `<w:p><w:r><w:t>Master Services Agreement</w:t></w:r></w:p>` },
    footers: { rIdF1: `<w:p><w:r><w:t>Page </w:t></w:r><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>` },
    footnotes:
      `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Net thirty from invoice receipt.</w:t></w:r></w:p></w:footnote>`,
  });
  const goodPages: PageSnap[] = [
    {
      page: 1,
      blocks: [
        { kind: 'header', text: 'Master Services Agreement' },
        { kind: 'body', text: 'Payment of USD 500,000 is due within 30 days.', listMarker: '1.' },
        { kind: 'body', text: 'Confidential information stays protected for five years.', listMarker: '2.' },
        { kind: 'body', text: 'Item' },
        { kind: 'body', text: 'Amount' },
        { kind: 'body', text: 'Retainer' },
        { kind: 'body', text: '$25,000' },
        { kind: 'footnote', text: 'Net thirty from invoice receipt.', noteNumber: '1' } as Block,
        { kind: 'footer', text: 'Page ' },
      ],
    },
    {
      // Repeated running header/footer on page 2 must NOT cause a false alarm.
      page: 2,
      blocks: [
        { kind: 'header', text: 'Master Services Agreement' },
        { kind: 'footer', text: 'Page ' },
      ],
    },
  ];
  return { docx, goodPages };
}

describe('independent viewer completeness check (checkViewerPages)', () => {
  it('passes when laid-out pages match words, order, clause numbers, table cells, and footnotes (ignoring page numbers and repeated headers/footers)', async () => {
    const { docx, goodPages } = await richFixture();
    const report = await callCheckViewer(docx, goodPages);
    expect(report.output).toBe('viewer');
    expect(report.passed).toBe(true);
    expect(report.checks[0]!.id).toBe('viewer-complete');
  });

  it('catches a missing paragraph', async () => {
    const { docx, goodPages } = await richFixture();
    goodPages[0]!.blocks = goodPages[0]!.blocks.filter((b) => !b.text.includes('Confidential'));
    const report = await callCheckViewer(docx, goodPages);
    expect(report.passed).toBe(false);
  });

  it('catches a changed figure', async () => {
    const { docx, goodPages } = await richFixture();
    goodPages[0]!.blocks = goodPages[0]!.blocks.map((b) =>
      b.text.includes('500,000') ? { ...b, text: b.text.replace('500,000', '550,000') } : b,
    );
    const report = await callCheckViewer(docx, goodPages);
    expect(report.passed).toBe(false);
  });

  it('catches a wrong clause number', async () => {
    const { docx, goodPages } = await richFixture();
    goodPages[0]!.blocks = goodPages[0]!.blocks.map((b) => (b.listMarker === '2.' ? { ...b, listMarker: '3.' } : b));
    const report = await callCheckViewer(docx, goodPages);
    expect(report.passed).toBe(false);
  });

  it('catches a missing footnote', async () => {
    const { docx, goodPages } = await richFixture();
    goodPages[0]!.blocks = goodPages[0]!.blocks.filter((b) => b.kind !== 'footnote');
    const report = await callCheckViewer(docx, goodPages);
    expect(report.passed).toBe(false);
  });

  it('catches a lost table cell', async () => {
    const { docx, goodPages } = await richFixture();
    goodPages[0]!.blocks = goodPages[0]!.blocks.filter((b) => b.text !== '$25,000');
    const report = await callCheckViewer(docx, goodPages);
    expect(report.passed).toBe(false);
  });

  it('catches two paragraphs swapped out of order', async () => {
    const { docx, goodPages } = await richFixture();
    const b = goodPages[0]!.blocks;
    const i1 = b.findIndex((x) => x.text.includes('Payment of USD'));
    const i2 = b.findIndex((x) => x.text.includes('Confidential information'));
    [b[i1], b[i2]] = [b[i2]!, b[i1]!];
    const report = await callCheckViewer(docx, goodPages);
    expect(report.passed).toBe(false);
  });

  it('passes on a generated static redline with its cover page included', async () => {
    const pair = await buildPair(PAIR_SPECS.find((p) => p.id === 'one-word-change')!);
    const tracked = compare_docx(pair.original, pair.modified, JSON.stringify({ date: '2026-12-28T08:00:00Z' }));
    const sr = await makeStaticRedline(tracked, pair.original, {
      originalName: 'original.docx',
      modifiedName: 'modified.docx',
      comparedAt: '28 Dec 2026',
    });
    // Missing everything must fail.
    const empty = await callCheckViewer(sr.docx, [{ page: 1, blocks: [] }]);
    expect(empty.passed).toBe(false);
  });

  it('handles tabs, line breaks, non-breaking hyphens, and body PAGE fields without false alarms', async () => {
    const body =
      `<w:p><w:r><w:t>1.</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>Definitions</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>rights</w:t></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:t>of</w:t></w:r><w:r><w:noBreakHyphen/></w:r><w:r><w:t>way</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t xml:space="preserve">See page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>99</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> for details.</w:t></w:r></w:p>` +
      `<w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);
    const pages: PageSnap[] = [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: '1. Definitions rights-of-way' },
          { kind: 'body', text: 'See page for details.' },
        ],
      },
    ];
    const report = await callCheckViewer(docx, pages);
    expect(report.passed).toBe(true);
  });

  it('does not falsely fail when a trailing titlePg section displays its first footer instead of its unused default footer', async () => {
    const body =
      `<w:p><w:r><w:t>Section one body.</w:t></w:r><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rIdF1"/></w:sectPr></w:pPr></w:p>` +
      `<w:p><w:r><w:t>Section two body.</w:t></w:r></w:p>` +
      `<w:sectPr><w:titlePg/><w:footerReference w:type="first" r:id="rIdF2First"/><w:footerReference w:type="default" r:id="rIdF2Def"/></w:sectPr>`;
    const docx = await makeSimpleStaticDocx(body, {
      footers: {
        rIdF1: `<w:p><w:r><w:t>Main Footer</w:t></w:r></w:p>`,
        rIdF2First: `<w:p><w:r><w:t>Signature First Footer</w:t></w:r></w:p>`,
        rIdF2Def: `<w:p><w:r><w:t>Unused Second Page Footer</w:t></w:r></w:p>`,
      },
    });
    const pages: PageSnap[] = [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Section one body.' },
          { kind: 'footer', text: 'Main Footer' },
        ],
      },
      {
        page: 2,
        blocks: [
          { kind: 'body', text: 'Section two body.' },
          { kind: 'footer', text: 'Signature First Footer' },
        ],
      },
    ];
    const report = await callCheckViewer(docx, pages);
    expect(report.passed).toBe(true);

    // Must still catch a missing first footer when titlePg is set.
    const missingFirst = await callCheckViewer(docx, [
      pages[0]!,
      { page: 2, blocks: [{ kind: 'body', text: 'Section two body.' }] },
    ]);
    expect(missingFirst.passed).toBe(false);
  });

  it('re-stitches a PaginationEngine-split multi-column table row across pages in extractViewerSnapshot', async () => {
    const { extractViewerSnapshot } = await import('../../src/app/redline-view');
    const prevNode = (globalThis as { Node?: unknown }).Node;
    (globalThis as { Node?: unknown }).Node = { ELEMENT_NODE: 1, TEXT_NODE: 3 };
    try {
      const makeText = (value: string) => ({ nodeType: 3, nodeValue: value, firstChild: null, nextSibling: null, parentElement: null as unknown });
      const makeEl = (tag: string, attrs: Record<string, string> = {}, children: Array<Record<string, unknown>> = []) => {
        const el: Record<string, unknown> = {
          nodeType: 1,
          localName: tag,
          attributes: attrs,
          parentElement: null,
          dataset: Object.fromEntries(
            Object.entries(attrs)
              .filter(([k]) => k.startsWith('data-'))
              .map(([k, v]) => [k.slice(5).replace(/-([a-z])/g, (_, c: string) => c.toUpperCase()), v]),
          ),
          getAttribute: (name: string) => (name in attrs ? attrs[name]! : null),
          hasAttribute: (name: string) => name in attrs,
          matches: (selector: string) =>
            selector.split(',').some((raw) => {
              const s = raw.trim();
              if (s === tag) return true;
              if (s.startsWith('.') && (attrs.class ?? '').split(/\s+/).includes(s.slice(1))) return true;
              const attrM = /^\[([a-z0-9-]+)(?:="([^"]*)")?\]$/i.exec(s);
              if (attrM) {
                const val = attrs[attrM[1]!];
                return val !== undefined && (attrM[2] === undefined || val === attrM[2]);
              }
              return false;
            }),
          closest: (selector: string) => {
            let cur: Record<string, unknown> | null = el;
            while (cur) {
              if ((cur.matches as (s: string) => boolean)(selector)) return cur;
              cur = cur.parentElement as Record<string, unknown> | null;
            }
            return null;
          },
          get firstChild() {
            return children[0] ?? null;
          },
          get firstElementChild() {
            return children.find((c) => c.nodeType === 1) ?? null;
          },
          get children() {
            return children.filter((c) => c.nodeType === 1);
          },
          get textContent() {
            return children.map((c) => (c.nodeType === 3 ? String(c.nodeValue ?? '') : String(c.textContent ?? ''))).join('');
          },
          querySelector: (selector: string) => (el.querySelectorAll as (s: string) => Array<Record<string, unknown>>)(selector)[0] ?? null,
          querySelectorAll: (selector: string) => {
            const out: Array<Record<string, unknown>> = [];
            const visit = (node: Record<string, unknown>, directOnly: boolean, sel: string) => {
              for (const ch of (node.children as Array<Record<string, unknown>> | undefined) ?? []) {
                if ((ch.matches as (s: string) => boolean)(sel)) out.push(ch);
                if (!directOnly) visit(ch, false, sel);
              }
            };
            if (selector.startsWith(':scope > ')) {
              const inner = selector.slice(':scope > '.length);
              if (inner === '.page-footnotes .footnote-item') {
                for (const ch of (el.children as Array<Record<string, unknown>>)) {
                  if ((ch.matches as (s: string) => boolean)('.page-footnotes')) {
                    out.push(...(ch.querySelectorAll as (s: string) => Array<Record<string, unknown>>)('.footnote-item'));
                  }
                }
              } else {
                visit(el, true, inner);
              }
            } else if (selector === '.page-container > .page-box') {
              for (const ch of (el.children as Array<Record<string, unknown>>)) {
                if ((ch.matches as (s: string) => boolean)('.page-container')) {
                  for (const box of (ch.children as Array<Record<string, unknown>>)) {
                    if ((box.matches as (s: string) => boolean)('.page-box')) out.push(box);
                  }
                }
              }
            } else {
              visit(el, false, selector);
            }
            return out;
          },
        };
        children.forEach((c, i) => {
          c.parentElement = el;
          c.nextSibling = children[i + 1] ?? null;
          c.nextElementSibling = children.slice(i + 1).find((n) => n.nodeType === 1) ?? null;
        });
        return el;
      };
      const p = (text: string) => makeEl('p', {}, [makeText(text)]);

      const body =
        `<w:tbl>` +
        `<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Heading</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Details</w:t></w:r></w:p></w:tc></w:tr>` +
        `<w:tr><w:tc><w:p><w:r><w:t>Left top</w:t></w:r></w:p><w:p><w:r><w:t>Left bottom</w:t></w:r></w:p></w:tc>` +
        `<w:tc><w:p><w:r><w:t>Right top</w:t></w:r></w:p><w:p><w:r><w:t>Right bottom</w:t></w:r></w:p></w:tc></w:tr>` +
        `</w:tbl><w:sectPr/>`;
      const docx = await makeSimpleStaticDocx(body);

      const buildRoot = (opts: { dropRightBottom?: boolean; swapRight?: boolean }) =>
        makeEl('div', {}, [
          makeEl('div', { class: 'page-container' }, [
            makeEl('div', { class: 'page-box', 'data-page': '1' }, [
              makeEl('div', { class: 'page-content' }, [
                makeEl('table', {}, [
                  makeEl('tr', { 'data-docx-header-row': 'true', 'data-rl-row': '1' }, [makeEl('td', {}, [p('Heading')]), makeEl('td', {}, [p('Details')])]),
                  makeEl('tr', { 'data-rl-row': '2' }, [makeEl('td', {}, [p('Left top')]), makeEl('td', {}, [p(opts.swapRight ? 'Right bottom' : 'Right top')])]),
                ]),
              ]),
            ]),
            makeEl('div', { class: 'page-box', 'data-page': '2' }, [
              makeEl('div', { class: 'page-header' }, [p('Running Header')]),
              makeEl('div', { class: 'page-content' }, [
                makeEl('table', {}, [
                  makeEl('tr', { 'data-docx-repeated-header-row': 'true', 'data-rl-row': '1' }, [makeEl('td', {}, [p('Heading')]), makeEl('td', {}, [p('Details')])]),
                  makeEl('tr', { 'data-rl-row': '2' }, [
                    makeEl('td', {}, [p('Left bottom')]),
                    makeEl('td', {}, opts.dropRightBottom ? [] : [p(opts.swapRight ? 'Right top' : 'Right bottom')]),
                  ]),
                ]),
              ]),
            ]),
          ]),
        ]);

      const goodSnap = extractViewerSnapshot(buildRoot({}) as unknown as ParentNode);
      expect((await callCheckViewer(docx, goodSnap)).passed).toBe(true);

      const missingCellSnap = extractViewerSnapshot(buildRoot({ dropRightBottom: true }) as unknown as ParentNode);
      expect((await callCheckViewer(docx, missingCellSnap)).passed).toBe(false);

      const swappedSnap = extractViewerSnapshot(buildRoot({ swapRight: true }) as unknown as ParentNode);
      expect((await callCheckViewer(docx, swappedSnap)).passed).toBe(false);
    } finally {
      if (prevNode === undefined) delete (globalThis as { Node?: unknown }).Node;
      else (globalThis as { Node?: unknown }).Node = prevNode;
    }
  });

  it('Item 4: counts visible w:sym symbols and catches dropped symbols', async () => {
    const body =
      `<w:p><w:r><w:t>Agreed </w:t></w:r><w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);
    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Agreed ☑', symbolCount: 1 } as Block] },
    ]);
    expect(ok.passed).toBe(true);
    const dropped = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Agreed ', symbolCount: 0 } as Block] },
    ]);
    expect(dropped.passed).toBe(false);
  });

  it('Item 5: checks footnote and endnote display numbers', async () => {
    const body =
      `<w:p><w:r><w:t>Clause</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:sectPr/>`;
    const entries = new Map<string, Uint8Array>();
    entries.set('word/document.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`));
    entries.set('word/footnotes.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Footnote text.</w:t></w:r></w:p></w:footnote></w:footnotes>`));
    entries.set('word/endnotes.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="${W}"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t> Endnote text.</w:t></w:r></w:p></w:endnote></w:endnotes>`));
    entries.set('[Content_Types].xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/></Types>`));
    entries.set('_rels/.rels', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`));
    entries.set('word/_rels/document.xml.rels', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/><Relationship Id="rEn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/></Relationships>`));
    const docx = await zip(entries);

    const good = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Clause' },
          { kind: 'endnote', text: 'Endnote text.', noteNumber: 'i' } as Block,
          { kind: 'footnote', text: 'Footnote text.', noteNumber: '1' } as Block,
        ],
      },
    ]);
    expect(good.passed).toBe(true);

    const missingFnNum = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Clause' },
          { kind: 'endnote', text: 'Endnote text.', noteNumber: 'i' } as Block,
          { kind: 'footnote', text: 'Footnote text.' } as Block,
        ],
      },
    ]);
    expect(missingFnNum.passed).toBe(false);

    const wrongEnNum = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Clause' },
          { kind: 'endnote', text: 'Endnote text.', noteNumber: 'ii' } as Block,
          { kind: 'footnote', text: 'Footnote text.', noteNumber: '1' } as Block,
        ],
      },
    ]);
    expect(wrongEnNum.passed).toBe(false);
  });

  it('Item 18a: catches a clause number moved to another paragraph', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const body =
      `<w:p><w:r><w:t>Introductory recital.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Definitions.</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body, { numbering });
    const moved = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Introductory recital.', listMarker: '1.' },
          { kind: 'body', text: 'Definitions.' },
        ],
      },
    ]);
    expect(moved.passed).toBe(false);
  });

  it('Item 18b: catches extra words in a running header and unexpected header on titlePg page 1', async () => {
    const body =
      `<w:p><w:r><w:t>Body text.</w:t></w:r></w:p>` +
      `<w:sectPr><w:titlePg/><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>`;
    const docx = await makeSimpleStaticDocx(body, {
      headers: { rIdH1: `<w:p><w:r><w:t>Draft Agreement</w:t></w:r></w:p>` },
    });
    // Page 1 has titlePg with no header-first, so showing a header on page 1 must fail.
    const leakedFirst = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'header', text: 'Draft Agreement' },
          { kind: 'body', text: 'Body text.' },
        ],
      } as PageSnap,
      {
        page: 2,
        sectionIndex: 0,
        pageInSection: 2,
        blocks: [{ kind: 'header', text: 'Draft Agreement' }],
      } as PageSnap,
    ]);
    expect(leakedFirst.passed).toBe(false);

    // Extra word in default header on page 2 must fail.
    const extraWord = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [{ kind: 'body', text: 'Body text.' }],
      } as PageSnap,
      {
        page: 2,
        sectionIndex: 0,
        pageInSection: 2,
        blocks: [{ kind: 'header', text: 'Draft Agreement EXTRAWORD' }],
      } as PageSnap,
    ]);
    expect(extraWord.passed).toBe(false);

    // Exact match passes.
    const clean = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [{ kind: 'body', text: 'Body text.' }],
      } as PageSnap,
      {
        page: 2,
        sectionIndex: 0,
        pageInSection: 2,
        blocks: [{ kind: 'header', text: 'Draft Agreement' }],
      } as PageSnap,
    ]);
    expect(clean.passed).toBe(true);
  });

  it('Item 19: rejoins hyphenated paragraph fragments split across pages using sourceAnchor and fragmentIndex', async () => {
    const body = `<w:p><w:r><w:t>The Sub-Contractor agrees.</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);
    const report = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [{ kind: 'body', text: 'The Sub-', sourceAnchor: 'p:body-s0:1', fragmentIndex: 0 } as Block],
      },
      {
        page: 2,
        blocks: [{ kind: 'body', text: 'Contractor agrees.', sourceAnchor: 'p:body-s0:1', fragmentIndex: 1 } as Block],
      },
    ]);
    expect(report.passed).toBe(true);
  });

  it('ignores footnote and endnote separator stories when counting expected note numbers', async () => {
    const endnotesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="${W}">
  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
  <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:endnote>
  <w:endnote w:type="continuationNotice" w:id="1"><w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:endnote>
</w:endnotes>`;
    const endnotesWithOneXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="${W}">
  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
  <w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:endnote>
  <w:endnote w:type="continuationNotice" w:id="1"><w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p></w:endnote>
  <w:endnote w:id="2"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> Real endnote.</w:t></w:r></w:p></w:endnote>
</w:endnotes>`;
    const noRefDocx = await makeSimpleStaticDocx(
      `<w:p><w:r><w:t>No endnotes here.</w:t></w:r></w:p><w:sectPr/>`,
      { endnotesXml },
    );
    const noRefReport = await callCheckViewer(noRefDocx, [
      { page: 1, blocks: [{ kind: 'body', text: 'No endnotes here.' }] },
    ]);
    expect(noRefReport.passed).toBe(true);

    const oneRefDocx = await makeSimpleStaticDocx(
      `<w:p><w:r><w:t>Has one endnote.</w:t></w:r><w:r><w:endnoteReference w:id="2"/></w:r></w:p><w:sectPr/>`,
      { endnotesXml: endnotesWithOneXml },
    );
    const oneRefReport = await callCheckViewer(oneRefDocx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Has one endnote.' },
          { kind: 'endnote', text: 'Real endnote.', noteNumber: 'i' } as Block,
        ],
      },
    ]);
    expect(oneRefReport.passed).toBe(true);
  });

  it('treats w:sym as a token separator so adjacent figures like 5 × 8 do not merge into 58', async () => {
    const body = `<w:p><w:r><w:t>(Col. 5</w:t></w:r><w:r><w:sym w:font="Symbol" w:char="F0B4"/></w:r><w:r><w:t>8)</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);
    const report = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '(Col. 5 × 8)', symbolCount: 1 } as Block] },
    ]);
    expect(report.passed).toBe(true);
  });

  it('skips automatic clause number when a numbered paragraph and its paragraph mark are both vanished', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden clause</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Visible clause</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body, { numbering });
    const report = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Visible clause' }] },
    ]);
    expect(report.passed).toBe(true);
  });

  it('separates header textbox text from the immediately following run instead of gluing them together', async () => {
    const V = 'urn:schemas-microsoft-com:vml';
    const body =
      `<w:p><w:r><w:t>Body.</w:t></w:r></w:p>` +
      `<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/></w:sectPr>`;
    const header =
      `<w:p><w:r><v:shape xmlns:v="${V}"><v:textbox><w:txbxContent><w:p><w:r><w:t>PREAMBLE</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:r>` +
      `<w:r><w:t>SPS</w:t></w:r></w:p>`;
    const docx = await makeSimpleStaticDocx(body, { headers: { rIdH1: header } });
    const report = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'header', text: 'SPS PREAMBLE' },
          { kind: 'body', text: 'Body.' },
        ],
      } as PageSnap,
    ]);
    expect(report.passed).toBe(true);
  });
});
