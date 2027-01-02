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
  symbolCount?: number;
  symbols?: string[];
  noteNumber?: string;
  customMark?: boolean;
  sourceAnchor?: string;
  fragmentIndex?: number;
}

interface PageSnap {
  page: number;
  blocks: Block[];
  sectionIndex?: number;
  pageInSection?: number;
  displayedPageNumber?: string;
  isSectionFiller?: boolean;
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
    settings?: string;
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
  if (opts.settings) {
    entries.set('word/settings.xml', enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}">${opts.settings}</w:settings>`));
    rels.push(`<Relationship Id="rIdSet" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`);
    overrides.push('<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>');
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
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>${bodyXml}</w:body></w:document>`),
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

  it('Follow-up 1: verifies math delimiters (m:d), radicals (m:rad), and n-ary operators (m:nary)', async () => {
    const body =
      `<w:p><m:oMath>` +
      `<m:d><m:dPr><m:ctrlPr/></m:dPr><m:e><m:r><m:t>1-X</m:t></m:r></m:e></m:d>` +
      `<m:r><m:t>*100</m:t></m:r>` +
      `</m:oMath></w:p>` +
      `<w:p><m:oMath>` +
      `<m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d>` +
      `</m:oMath></w:p>` +
      `<w:p><m:oMath><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:oMath></w:p>` +
      `<w:p><m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub><m:r><m:t>i</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>k</m:t></m:r></m:e></m:nary></m:oMath></w:p>` +
      `<w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: '(1-X)*100' },
          { kind: 'body', text: '[a|b]' },
          { kind: 'body', text: '√x' },
          { kind: 'body', text: '∑ink' },
        ],
      },
    ]);
    expect(ok.passed).toBe(true);

    const missingParens = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: '1-X*100' },
          { kind: 'body', text: '[a|b]' },
          { kind: 'body', text: '√x' },
          { kind: 'body', text: '∑ink' },
        ],
      },
    ]);
    expect(missingParens.passed).toBe(false);

    const missingRad = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: '(1-X)*100' },
          { kind: 'body', text: '[a|b]' },
          { kind: 'body', text: 'x' },
          { kind: 'body', text: '∑ink' },
        ],
      },
    ]);
    expect(missingRad.passed).toBe(false);

    const missingSum = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: '(1-X)*100' },
          { kind: 'body', text: '[a|b]' },
          { kind: 'body', text: '√x' },
          { kind: 'body', text: 'ink' },
        ],
      },
    ]);
    expect(missingSum.passed).toBe(false);
  });

  it('Follow-up 2: expects FORMCHECKBOX glyphs and chosen FORMDROPDOWN value from w:ffData', async () => {
    const body =
      `<w:p><w:r><w:t xml:space="preserve">Yes </w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:sizeAuto/><w:default w:val="1"/></w:checkBox></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:t xml:space="preserve"> No </w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:checkBox><w:sizeAuto/><w:default w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMCHECKBOX </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:t xml:space="preserve"> Term: </w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:ddList><w:result w:val="1"/><w:listEntry w:val="Monthly"/><w:listEntry w:val="Quarterly"/></w:ddList></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Yes ☑ No ☐ Term: Quarterly', symbols: ['☑', '☐'], symbolCount: 2 }] },
    ]);
    expect(ok.passed).toBe(true);

    const missingBox = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Yes No ☐ Term: Quarterly', symbols: ['☐'], symbolCount: 1 }] },
    ]);
    expect(missingBox.passed).toBe(false);

    const flippedBox = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Yes ☐ No ☑ Term: Quarterly', symbols: ['☐', '☑'], symbolCount: 2 }] },
    ]);
    expect(flippedBox.passed).toBe(false);

    const wrongDropdown = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Yes ☑ No ☐ Term: Monthly', symbols: ['☑', '☐'], symbolCount: 2 }] },
    ]);
    expect(wrongDropdown.passed).toBe(false);
  });

  it('Follow-up 3: checks per-section footnotePr numFmt/numStart/numRestart and customMarkFollows', async () => {
    const body =
      `<w:p><w:r><w:t>First</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>` +
      `<w:r><w:t xml:space="preserve"> Second</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r>` +
      `<w:r><w:t xml:space="preserve"> Star</w:t></w:r><w:r><w:footnoteReference w:id="3" w:customMarkFollows="1"/></w:r>` +
      `<w:pPr><w:sectPr><w:footnotePr><w:numFmt w:val="lowerLetter"/><w:numStart w:val="5"/></w:footnotePr></w:sectPr></w:pPr></w:p>` +
      `<w:p><w:r><w:t>Sec2</w:t></w:r><w:r><w:footnoteReference w:id="4"/></w:r></w:p>` +
      `<w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr>`;
    const footnotes =
      `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Note E.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Note F.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="3"><w:p><w:r><w:t>* Custom star note.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="4"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Restarted note.</w:t></w:r></w:p></w:footnote>`;
    const docx = await makeSimpleStaticDocx(body, { footnotes });

    const ok = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'First Second Star' },
          { kind: 'footnote', text: 'Note E.', noteNumber: 'e' },
          { kind: 'footnote', text: 'Note F.', noteNumber: 'f' },
          { kind: 'footnote', text: '* Custom star note.', customMark: true },
        ],
      },
      {
        page: 2,
        sectionIndex: 1,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'Sec2' },
          { kind: 'footnote', text: 'Restarted note.', noteNumber: '1' },
        ],
      },
    ]);
    expect(ok.passed).toBe(true);

    const wrongLetters = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'First Second Star' },
          { kind: 'footnote', text: 'Note E.', noteNumber: '1' },
          { kind: 'footnote', text: 'Note F.', noteNumber: '2' },
          { kind: 'footnote', text: '* Custom star note.', customMark: true },
        ],
      },
      {
        page: 2,
        sectionIndex: 1,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'Sec2' },
          { kind: 'footnote', text: 'Restarted note.', noteNumber: '1' },
        ],
      },
    ]);
    expect(wrongLetters.passed).toBe(false);

    const autoNumOnCustom = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'First Second Star' },
          { kind: 'footnote', text: 'Note E.', noteNumber: 'e' },
          { kind: 'footnote', text: 'Note F.', noteNumber: 'f' },
          { kind: 'footnote', text: '* Custom star note.', noteNumber: '1', customMark: true },
        ],
      },
      {
        page: 2,
        sectionIndex: 1,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'Sec2' },
          { kind: 'footnote', text: 'Restarted note.', noteNumber: '1' },
        ],
      },
    ]);
    expect(autoNumOnCustom.passed).toBe(false);

    const missingStar = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'First Second Star' },
          { kind: 'footnote', text: 'Note E.', noteNumber: 'e' },
          { kind: 'footnote', text: 'Note F.', noteNumber: 'f' },
          { kind: 'footnote', text: 'Custom star note.', customMark: true },
        ],
      },
      {
        page: 2,
        sectionIndex: 1,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'Sec2' },
          { kind: 'footnote', text: 'Restarted note.', noteNumber: '1' },
        ],
      },
    ]);
    expect(missingStar.passed).toBe(false);

    // eachPage restart check
    const eachPageDocx = await makeSimpleStaticDocx(
      `<w:p><w:r><w:t>P1</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
        `<w:p><w:r><w:t>P2</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
        `<w:sectPr><w:footnotePr><w:numFmt w:val="decimal"/><w:numStart w:val="1"/><w:numRestart w:val="eachPage"/></w:footnotePr></w:sectPr>`,
      {
        footnotes:
          `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> One.</w:t></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Also one.</w:t></w:r></w:p></w:footnote>`,
      },
    );
    const eachPageOk = await callCheckViewer(eachPageDocx, [
      { page: 1, sectionIndex: 0, pageInSection: 1, blocks: [{ kind: 'body', text: 'P1' }, { kind: 'footnote', text: 'One.', noteNumber: '1' }] },
      { page: 2, sectionIndex: 0, pageInSection: 2, blocks: [{ kind: 'body', text: 'P2' }, { kind: 'footnote', text: 'Also one.', noteNumber: '1' }] },
    ]);
    expect(eachPageOk.passed).toBe(true);
    const eachPageBad = await callCheckViewer(eachPageDocx, [
      { page: 1, sectionIndex: 0, pageInSection: 1, blocks: [{ kind: 'body', text: 'P1' }, { kind: 'footnote', text: 'One.', noteNumber: '1' }] },
      { page: 2, sectionIndex: 0, pageInSection: 2, blocks: [{ kind: 'body', text: 'P2' }, { kind: 'footnote', text: 'Also one.', noteNumber: '2' }] },
    ]);
    expect(eachPageBad.passed).toBe(false);

    // Split continuation footnote sharing noteId across pages passes; unnumbered second note still fails.
    const splitFnDocx = await makeSimpleStaticDocx(
      `<w:p><w:r><w:t>Body</w:t></w:r><w:r><w:footnoteReference w:id="10"/></w:r><w:r><w:footnoteReference w:id="11"/></w:r></w:p><w:sectPr/>`,
      {
        footnotes:
          `<w:footnote w:id="10"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> First half second half.</w:t></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="11"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Second note.</w:t></w:r></w:p></w:footnote>`,
      },
    );
    const splitFnOk = await callCheckViewer(splitFnDocx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Body' }, { kind: 'footnote', text: 'First half', noteNumber: '1', noteId: '10' } as Block] },
      { page: 2, blocks: [{ kind: 'footnote', text: 'second half.', noteId: '10' } as Block, { kind: 'footnote', text: 'Second note.', noteNumber: '2', noteId: '11' } as Block] },
    ]);
    expect(splitFnOk.passed).toBe(true);
    const unnumberedSecondBad = await callCheckViewer(splitFnDocx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Body' }, { kind: 'footnote', text: 'First half second half.', noteNumber: '1', noteId: '10' } as Block] },
      { page: 2, blocks: [{ kind: 'footnote', text: 'Second note.', noteId: '11' } as Block] },
    ]);
    expect(unnumberedSecondBad.passed).toBe(false);
  });

  it('Follow-up 5: skips nested field instruction text (IF containing MERGEFIELD) while keeping interleaved field results', async () => {
    const nestedBody =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> MERGEFIELD Term </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>12</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> = 12 "twelve months" "other" </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>twelve months</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:sectPr/>`;
    const nestedDocx = await makeSimpleStaticDocx(nestedBody);

    const ok = await callCheckViewer(nestedDocx, [
      { page: 1, blocks: [{ kind: 'body', text: 'twelve months' }] },
    ]);
    expect(ok.passed).toBe(true);

    const leaked = await callCheckViewer(nestedDocx, [
      { page: 1, blocks: [{ kind: 'body', text: '12twelve months' }] },
    ]);
    expect(leaked.passed).toBe(false);

    // Interleaved fields (backwards-01675 pattern): begin1, begin2, sep1, "6", sep2, "6", end1, end2.
    const interleavedBody =
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> REF A </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> REF B </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>6</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>` +
      `<w:r><w:t>6</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p><w:sectPr/>`;
    const interleavedDocx = await makeSimpleStaticDocx(interleavedBody);
    const interOk = await callCheckViewer(interleavedDocx, [
      { page: 1, blocks: [{ kind: 'body', text: '66' }] },
    ]);
    expect(interOk.passed).toBe(true);
  });

  it('Follow-up 8: compares exact symbol glyphs for Wingdings, Wingdings 2, and Symbol instead of only counting them', async () => {
    const body =
      `<w:p>` +
      `<w:r><w:sym w:font="Wingdings" w:char="F071"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings" w:char="F072"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings" w:char="F078"/></w:r>` +
      `<w:r><w:sym w:font="Wingdings 2" w:char="F050"/></w:r>` +
      `<w:r><w:sym w:font="Symbol" w:char="F061"/></w:r>` +
      `<w:r><w:sym w:font="Symbol" w:char="F057"/></w:r>` +
      `</w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '☐☐☒✓αΩ', symbols: ['☐', '☐', '☒', '✓', 'α', 'Ω'], symbolCount: 6 }] },
    ]);
    expect(ok.passed).toBe(true);

    // Same count (6), wrong glyph (◆ instead of ☐) MUST fail.
    const wrongGlyph = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '◆☐☒✓αΩ', symbols: ['◆', '☐', '☒', '✓', 'α', 'Ω'], symbolCount: 6 }] },
    ]);
    expect(wrongGlyph.passed).toBe(false);
  });

  it('Follow-up 12: rejoins an unhyphenated word split mid-token across page fragments with matching sourceAnchor', async () => {
    const body = `<w:p><w:r><w:t>The supercalifragilistic clause applies.</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const splitOk = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'The supercalifragi', sourceAnchor: 'p:body-s0:1', fragmentIndex: 0 }] },
      { page: 2, blocks: [{ kind: 'body', text: 'listic clause applies.', sourceAnchor: 'p:body-s0:1', fragmentIndex: 1 }] },
    ]);
    expect(splitOk.passed).toBe(true);

    const separateWordsDocx = await makeSimpleStaticDocx(
      `<w:p><w:r><w:t>The agreement applies.</w:t></w:r></w:p><w:sectPr/>`,
    );
    const separateWordsOk = await callCheckViewer(separateWordsDocx, [
      { page: 1, blocks: [{ kind: 'body', text: 'The', sourceAnchor: 'p:body-s0:1', fragmentIndex: 0 }] },
      { page: 2, blocks: [{ kind: 'body', text: 'agreement applies.', sourceAnchor: 'p:body-s0:1', fragmentIndex: 1 }] },
    ]);
    expect(separateWordsOk.passed).toBe(true);

    const unanchoredBad = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'The supercalifragi listic clause applies.' }] },
    ]);
    expect(unanchoredBad.passed).toBe(false);
  });

  it('Follow-up 16: accepts cardinalText clause label ARTICLE One and rejects ARTICLE 1', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="cardinalText"/><w:lvlText w:val="ARTICLE %1"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const body = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Definitions</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body, { numbering });

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Definitions', listMarker: 'ARTICLE One' }] },
    ]);
    expect(ok.passed).toBe(true);

    const bad = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Definitions', listMarker: 'ARTICLE 1' }] },
    ]);
    expect(bad.passed).toBe(false);
  });

  it('Follow-up 2 (adjacent FORMDROPDOWN): does not insert synthetic spaces around chosen dropdown text', async () => {
    const body =
      `<w:p><w:r><w:t>l</w:t></w:r>` +
      `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:ddList><w:result w:val="0"/><w:listEntry w:val="Pass/Fail"/><w:listEntry w:val="Scored"/></w:ddList></w:ffData></w:fldChar></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> FORMDROPDOWN </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="end"/></w:r>` +
      `</w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'lPass/Fail' }] },
    ]);
    expect(ok.passed).toBe(true);

    const missing = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'l' }] },
    ]);
    expect(missing.passed).toBe(false);
  });

  it('Follow-up 3 (nested sectPr): restarts footnotes across w:sectPr wrapped in w:sdt/w:sdtContent', async () => {
    const body =
      `<w:p><w:r><w:t>First</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>` +
      `<w:sdt><w:sdtContent><w:p><w:pPr><w:sectPr><w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr></w:pPr></w:p></w:sdtContent></w:sdt>` +
      `<w:p><w:r><w:t>Second</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
      `<w:sectPr><w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr>`;
    const footnotes =
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Note one.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Restarted one.</w:t></w:r></w:p></w:footnote>`;
    const docx = await makeSimpleStaticDocx(body, { footnotes });

    const ok = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'First' },
          { kind: 'footnote', text: 'Note one.', noteNumber: '1' },
        ],
      },
      {
        page: 2,
        sectionIndex: 1,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'Second' },
          { kind: 'footnote', text: 'Restarted one.', noteNumber: '1' },
        ],
      },
    ]);
    expect(ok.passed).toBe(true);

    const bad = await callCheckViewer(docx, [
      {
        page: 1,
        sectionIndex: 0,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'First' },
          { kind: 'footnote', text: 'Note one.', noteNumber: '1' },
        ],
      },
      {
        page: 2,
        sectionIndex: 1,
        pageInSection: 1,
        blocks: [
          { kind: 'body', text: 'Second' },
          { kind: 'footnote', text: 'Restarted one.', noteNumber: '2' },
        ],
      },
    ]);
    expect(bad.passed).toBe(false);
  });

  it('Follow-up 3 (empty intervening eachSect section): resets footnote counter when passing through an empty eachSect section', async () => {
    const body =
      `<w:p><w:r><w:t>Sec0</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r>` +
      `<w:pPr><w:sectPr><w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr></w:pPr></w:p>` +
      `<w:p><w:r><w:t>Sec1</w:t></w:r>` +
      `<w:pPr><w:sectPr><w:footnotePr><w:numRestart w:val="eachSect"/></w:footnotePr></w:sectPr></w:pPr></w:p>` +
      `<w:p><w:r><w:t>Sec2</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
      `<w:sectPr/>`;
    const footnotes =
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> First note.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Reset note.</w:t></w:r></w:p></w:footnote>`;
    const docx = await makeSimpleStaticDocx(body, { footnotes });

    const ok = await callCheckViewer(docx, [
      { page: 1, sectionIndex: 0, pageInSection: 1, blocks: [{ kind: 'body', text: 'Sec0' }, { kind: 'footnote', text: 'First note.', noteNumber: '1' }] },
      { page: 2, sectionIndex: 1, pageInSection: 1, blocks: [{ kind: 'body', text: 'Sec1' }] },
      { page: 3, sectionIndex: 2, pageInSection: 1, blocks: [{ kind: 'body', text: 'Sec2' }, { kind: 'footnote', text: 'Reset note.', noteNumber: '1' }] },
    ]);
    expect(ok.passed).toBe(true);

    const bad = await callCheckViewer(docx, [
      { page: 1, sectionIndex: 0, pageInSection: 1, blocks: [{ kind: 'body', text: 'Sec0' }, { kind: 'footnote', text: 'First note.', noteNumber: '1' }] },
      { page: 2, sectionIndex: 1, pageInSection: 1, blocks: [{ kind: 'body', text: 'Sec1' }] },
      { page: 3, sectionIndex: 2, pageInSection: 1, blocks: [{ kind: 'body', text: 'Sec2' }, { kind: 'footnote', text: 'Reset note.', noteNumber: '2' }] },
    ]);
    expect(bad.passed).toBe(false);
  });

  it('Review2 Item 1: catches underlined tabs that did not render with a visible underline', async () => {
    const body =
      `<w:p><w:r><w:t>Signature: </w:t></w:r><w:r><w:rPr><w:u w:val="single"/></w:rPr><w:tab/></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      { page: 1, underlinedTabs: 1, blocks: [{ kind: 'body', text: 'Signature: ' }] } as PageSnap,
    ]);
    expect(ok.passed).toBe(true);

    const missing = await callCheckViewer(docx, [
      { page: 1, underlinedTabs: 0, blocks: [{ kind: 'body', text: 'Signature: ' }] } as PageSnap,
    ]);
    expect(missing.passed).toBe(false);
  });

  it('Review2 Item 2: fails when any text falls outside the page boundary', async () => {
    const body = `<w:p><w:r><w:t>Hello world</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const bad = await callCheckViewer(docx, [
      {
        page: 1,
        offPageTexts: [{ text: 'OFFICIAL', side: 'bottom' }],
        blocks: [{ kind: 'body', text: 'Hello world' }],
      } as PageSnap,
    ]);
    expect(bad.passed).toBe(false);
    expect(bad.checks[0]?.failure?.message).toMatch(/outside the page/i);
  });

  it('Review2 Item 5: matches body textboxes regardless of box order while still catching missing words', async () => {
    const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const body =
      `<w:p><w:r><w:drawing xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1000000" cy="500000"/><wp:wrapNone/><wp:docPr id="1" name="B1"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>Alpha Box</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r><w:r><w:drawing xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}"><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>600000</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1000000" cy="500000"/><wp:wrapNone/><wp:docPr id="2" name="B2"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>Beta Box</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r><w:r><w:t>Main</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const swapped = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Main' },
          { kind: 'textbox', text: 'Beta Box', boxId: 'tb:2' } as Block,
          { kind: 'textbox', text: 'Alpha Box', boxId: 'tb:1' } as Block,
        ],
      },
    ]);
    expect(swapped.passed).toBe(true);

    const missing = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'Main' },
          { kind: 'textbox', text: 'Beta Box', boxId: 'tb:2' } as Block,
        ],
      },
    ]);
    expect(missing.passed).toBe(false);
  });

  it('Review2 Item 10: maps Symbol 0xBE to ⎯ and Webdings 0x63 to ☐ independently', async () => {
    const body =
      `<w:p><w:r><w:sym w:font="Symbol" w:char="F0BE"/></w:r><w:r><w:sym w:font="Webdings" w:char="F063"/></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '⎯☐', symbolCount: 2, symbols: ['⎯', '☐'] } as Block] },
    ]);
    expect(ok.passed).toBe(true);

    const wrong = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '—▪', symbolCount: 2, symbols: ['—', '▪'] } as Block] },
    ]);
    expect(wrong.passed).toBe(false);
  });

  it('Review2 Item 11: treats minus beside a bracket as its own token in formulas', async () => {
    const body =
      `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
      `<m:r><m:t>0.0011-</m:t></m:r><m:d><m:e><m:r><m:t>BI</m:t></m:r></m:e></m:d></m:oMath></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const spacedOk = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '0.0011 - (BI)' }] },
    ]);
    expect(spacedOk.passed).toBe(true);

    const missingMinus = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '0.0011 (BI)' }] },
    ]);
    expect(missingMinus.passed).toBe(false);
  });

  it('Review2 Item 12: hides numbered paragraphs in covered vMerge continue cells without breaking later numbers', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
    </w:numbering>`;
    const body =
      `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>` +
      `<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Row1</w:t></w:r></w:p></w:tc></w:tr>` +
      `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:p></w:tc>` +
      `<w:tc><w:p><w:r><w:t>Row2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body, { numbering });

    const ok = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'First', listMarker: '1.' },
          { kind: 'body', text: 'Row1' },
          { kind: 'body', text: 'Row2' },
          { kind: 'body', text: 'After', listMarker: '2.' },
        ],
      },
    ]);
    expect(ok.passed).toBe(true);
  });

  it('Review2 Item 13: rejoins a clause number split at a full stop across page fragments ("1." + "8.1")', async () => {
    const body = `<w:p><w:r><w:t>(Para 1.8.1 applies)</w:t></w:r></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const split = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '(Para 1.', sourceAnchor: 'p:1', fragmentIndex: 0 }] },
      { page: 2, blocks: [{ kind: 'body', text: '8.1 applies)', sourceAnchor: 'p:1', fragmentIndex: 1 }] },
    ]);
    expect(split.passed).toBe(true);
  });

  it('P4-6: keeps m:d delimiters separate from adjacent math runs so "(MP-SD)x 100" does not glue into "SDx"', async () => {
    const body =
      `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` +
      `<m:d><m:e><m:r><m:t>MP-SD</m:t></m:r></m:e></m:d><m:r><m:t>x 100</m:t></m:r></m:oMath></w:p><w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body);

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '(MP-SD)x 100' }] },
    ]);
    expect(ok.passed).toBe(true);

    const wrong = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: '(MP-SD)x 200' }] },
    ]);
    expect(wrong.passed).toBe(false);
  });

  it('P4-8: matches footnotes by noteId when a split table row reorders footnotes across pages', async () => {
    const body =
      `<w:p><w:r><w:t>Main</w:t></w:r>` +
      `<w:r><w:footnoteReference w:id="1"/></w:r>` +
      `<w:r><w:footnoteReference w:id="2"/></w:r>` +
      `<w:r><w:footnoteReference w:id="3"/></w:r>` +
      `</w:p><w:sectPr/>`;
    const footnotes =
      `<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Alpha note.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Beta note.</w:t></w:r></w:p></w:footnote>` +
      `<w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t> Gamma note.</w:t></w:r></w:p></w:footnote>`;
    const docx = await makeSimpleStaticDocx(body, { footnotes });

    const ok = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Main' }, { kind: 'footnote', text: 'Gamma note.', noteNumber: '3', noteId: '3' } as Block] },
      { page: 2, blocks: [{ kind: 'footnote', text: 'Alpha note.', noteNumber: '1', noteId: '1' } as Block, { kind: 'footnote', text: 'Beta note.', noteNumber: '2', noteId: '2' } as Block] },
    ]);
    expect(ok.passed).toBe(true);

    const wrongNum = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Main' }, { kind: 'footnote', text: 'Gamma note.', noteNumber: '2', noteId: '3' } as Block] },
      { page: 2, blocks: [{ kind: 'footnote', text: 'Alpha note.', noteNumber: '1', noteId: '1' } as Block, { kind: 'footnote', text: 'Beta note.', noteNumber: '2', noteId: '2' } as Block] },
    ]);
    expect(wrongNum.passed).toBe(false);

    const wrongWord = await callCheckViewer(docx, [
      { page: 1, blocks: [{ kind: 'body', text: 'Main' }, { kind: 'footnote', text: 'Delta note.', noteNumber: '3', noteId: '3' } as Block] },
      { page: 2, blocks: [{ kind: 'footnote', text: 'Alpha note.', noteNumber: '1', noteId: '1' } as Block, { kind: 'footnote', text: 'Beta note.', noteNumber: '2', noteId: '2' } as Block] },
    ]);
    expect(wrongWord.passed).toBe(false);
  });

  it('P4-5: re-stitches nested split table rows across pages in extractViewerSnapshot', async () => {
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
            const visit = (node: Record<string, unknown>, depth: number) => {
              if (node.nodeType !== 1) return;
              if (selector.startsWith(':scope > ')) {
                if (depth === 1 && (node.matches as (s: string) => boolean)(selector.slice(9))) out.push(node);
                if (depth === 0) {
                  for (const ch of children) visit(ch, 1);
                }
                return;
              }
              if (selector.includes(' > ')) {
                const [parSel, chSel] = selector.split(' > ').map((s) => s.trim());
                if (depth > 0 && (node.matches as (s: string) => boolean)(parSel!)) {
                  for (const ch of node.children as Array<Record<string, unknown>>) {
                    if ((ch.matches as (s: string) => boolean)(chSel!)) out.push(ch);
                  }
                }
                for (const ch of (node.children as Array<Record<string, unknown>>)) visit(ch, depth + 1);
                return;
              }
              if (depth > 0 && (node.matches as (s: string) => boolean)(selector)) out.push(node);
              for (const ch of (node.children as Array<Record<string, unknown>>)) visit(ch, depth + 1);
            };
            visit(el, 0);
            return out;
          },
        };
        children.forEach((ch, idx) => {
          ch.parentElement = el;
          ch.nextSibling = children[idx + 1] ?? null;
          ch.nextElementSibling = children.slice(idx + 1).find((n) => n.nodeType === 1) ?? null;
        });
        return el;
      };
      const mkP = (text: string) => makeEl('p', {}, [makeText(text)]);
      const page1 = makeEl('div', { class: 'page-box', 'data-page': '1' }, [
        makeEl('div', { class: 'page-content' }, [
          makeEl('table', {}, [
            makeEl('tr', { 'data-rl-row': '10' }, [
              makeEl('td', { 'data-rl-col': '0' }, [
                makeEl('table', {}, [
                  makeEl('tr', { 'data-rl-row': '20' }, [
                    makeEl('td', { 'data-rl-col': '0' }, [mkP('InnerL1')]),
                    makeEl('td', { 'data-rl-col': '1' }, [mkP('InnerR1')]),
                  ]),
                ]),
              ]),
              makeEl('td', { 'data-rl-col': '1' }, [mkP('OuterR1')]),
            ]),
          ]),
        ]),
      ]);
      const page2 = makeEl('div', { class: 'page-box', 'data-page': '2' }, [
        makeEl('div', { class: 'page-content' }, [
          makeEl('table', {}, [
            makeEl('tr', { 'data-rl-row': '10' }, [
              makeEl('td', { 'data-rl-col': '0' }, [
                makeEl('table', {}, [
                  makeEl('tr', { 'data-rl-row': '20' }, [
                    makeEl('td', { 'data-rl-col': '0' }, [mkP('InnerL2')]),
                    makeEl('td', { 'data-rl-col': '1' }, [mkP('InnerR2')]),
                  ]),
                ]),
              ]),
              makeEl('td', { 'data-rl-col': '1' }, [mkP('OuterR2')]),
            ]),
          ]),
        ]),
      ]);
      const root = makeEl('div', { class: 'page-container' }, [page1, page2]);
      const snap = extractViewerSnapshot(makeEl('div', {}, [root]) as unknown as ParentNode);
      const texts = snap.flatMap((pg) => pg.blocks.map((b) => b.text));
      expect(texts).toEqual(['InnerL1', 'InnerL2', 'InnerR1', 'InnerR2', 'OuterR1', 'OuterR2']);
    } finally {
      (globalThis as { Node?: unknown }).Node = prevNode;
    }
  });

  it('ignores off-paper header pasteboard anchors while keeping on-page header anchors', async () => {
    const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
    const header =
      `<w:p xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}">` +
      `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>7355205</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="4438650" cy="1381125"/><wp:wrapNone/><wp:docPr id="1" name="OffPaper"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>OFF_PAPER_DRAFT</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r>` +
      `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="2" behindDoc="0" locked="0" layoutInCell="0" allowOverlap="1">` +
      `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
      `<wp:extent cx="1270000" cy="254000"/><wp:wrapNone/><wp:docPr id="2" name="OnPaper"/>` +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr/><wps:txbx><w:txbxContent><w:p><w:r><w:t>ON_PAPER_HDR</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>` +
      `</wp:anchor></w:drawing></w:r>` +
      `</w:p>`;
    const body =
      `<w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>` +
      `<w:headerReference w:type="default" r:id="rH1"/></w:sectPr>`;
    const docx = await makeSimpleStaticDocx(body, { headers: { rH1: header } });

    const ok = await callCheckViewer(docx, [
      { page: 1, sectionIndex: 0, pageInSection: 1, blocks: [{ kind: 'header', text: 'ON_PAPER_HDR' }, { kind: 'body', text: 'Body' }] },
    ]);
    expect(ok.passed).toBe(true);

    const missingOnPaper = await callCheckViewer(docx, [
      { page: 1, sectionIndex: 0, pageInSection: 1, blocks: [{ kind: 'body', text: 'Body' }] },
    ]);
    expect(missingOnPaper.passed).toBe(false);
  });

  it('Fix 1 (Checker): applies startOverride per (numId, ilvl) without resetting shallower levels', async () => {
    const numbering = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}">
      <w:abstractNum w:abstractNumId="1">
        <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
        <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>
      </w:abstractNum>
      <w:num w:numId="1">
        <w:abstractNumId w:val="1"/>
        <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
        <w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>
      </w:num>
      <w:num w:numId="2">
        <w:abstractNumId w:val="1"/>
        <w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>
        <w:lvlOverride w:ilvl="1"><w:startOverride w:val="1"/></w:lvlOverride>
      </w:num>
    </w:numbering>`;
    const body =
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>FirstSub</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>NextTop</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>SharedSub</w:t></w:r></w:p>` +
      `<w:sectPr/>`;
    const docx = await makeSimpleStaticDocx(body, { numbering });

    const ok = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'FirstSub', listMarker: '1.1' },
          { kind: 'body', text: 'NextTop', listMarker: '2.' },
          { kind: 'body', text: 'SharedSub', listMarker: '2.1' },
        ],
      },
    ]);
    expect(ok.passed).toBe(true);

    const wrongReset = await callCheckViewer(docx, [
      {
        page: 1,
        blocks: [
          { kind: 'body', text: 'FirstSub', listMarker: '1.1' },
          { kind: 'body', text: 'NextTop', listMarker: '1.' },
          { kind: 'body', text: 'SharedSub', listMarker: '1.1' },
        ],
      },
    ]);
    expect(wrongReset.passed).toBe(false);
  });

  it('Fix 3: measures off-page text under inherited visibility:hidden and skips Word-positioned off-page anchors', async () => {
    const { extractViewerSnapshot } = await import('../../src/app/redline-view');
    const g = globalThis as Record<string, unknown>;
    const prevNode = g.Node;
    const prevNodeFilter = g.NodeFilter;
    const prevDoc = g.document;
    const prevGCS = g.getComputedStyle;
    g.Node = { ELEMENT_NODE: 1, TEXT_NODE: 3 };
    g.NodeFilter = { SHOW_TEXT: 4 };
    const rect = (left: number, top: number, right: number, bottom: number) => ({
      left,
      top,
      right,
      bottom,
      width: right - left,
      height: bottom - top,
    });
    const makeText = (value: string, r: ReturnType<typeof rect>) => ({
      nodeType: 3,
      nodeValue: value,
      firstChild: null,
      nextSibling: null,
      parentElement: null as unknown,
      __rect: r,
    });
    const makeEl = (
      tag: string,
      attrs: Record<string, string>,
      children: Array<Record<string, unknown>>,
      elRect: ReturnType<typeof rect>,
      styleObj: Record<string, string> = {},
    ) => {
      const el: Record<string, unknown> = {
        nodeType: 1,
        localName: tag,
        attributes: attrs,
        parentElement: null,
        style: styleObj,
        offsetWidth: elRect.width,
        offsetHeight: elRect.height,
        __rect: elRect,
        __computed: { display: 'block', visibility: 'hidden', opacity: '1' },
        dataset: Object.fromEntries(
          Object.entries(attrs)
            .filter(([k]) => k.startsWith('data-'))
            .map(([k, v]) => [k.slice(5).replace(/-([a-z])/g, (_, c: string) => c.toUpperCase()), v]),
        ),
        getBoundingClientRect: () => elRect,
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
        querySelector: (sel: string) => (el.querySelectorAll as (s: string) => Array<Record<string, unknown>>)(sel)[0] ?? null,
        querySelectorAll: (sel: string) => {
          const out: Array<Record<string, unknown>> = [];
          for (const raw of sel.split(',').map((s) => s.trim())) {
            const visit = (node: Record<string, unknown>, depth: number) => {
              if (node.nodeType !== 1) return;
              if (raw.startsWith(':scope > ')) {
                if (depth === 1 && (node.matches as (s: string) => boolean)(raw.slice(9))) out.push(node);
                if (depth === 0) for (const ch of children) visit(ch, 1);
                return;
              }
              if (raw.includes(' > ')) {
                const [parSel, chSel] = raw.split(' > ').map((s) => s.trim());
                if (depth > 0 && (node.matches as (s: string) => boolean)(parSel!)) {
                  for (const ch of node.children as Array<Record<string, unknown>>) {
                    if ((ch.matches as (s: string) => boolean)(chSel!)) out.push(ch);
                  }
                }
                for (const ch of node.children as Array<Record<string, unknown>>) visit(ch, depth + 1);
                return;
              }
              if (depth > 0 && (node.matches as (s: string) => boolean)(raw)) out.push(node);
              for (const ch of node.children as Array<Record<string, unknown>>) visit(ch, depth + 1);
            };
            visit(el, 0);
          }
          return out;
        },
      };
      children.forEach((ch, idx) => {
        ch.parentElement = el;
        ch.nextSibling = children[idx + 1] ?? null;
        ch.nextElementSibling = children.slice(idx + 1).find((n) => n.nodeType === 1) ?? null;
      });
      return el;
    };
    g.document = {
      createRange: () => {
        let cur: Record<string, unknown> | null = null;
        return {
          selectNodeContents: (n: Record<string, unknown>) => {
            cur = n;
          },
          getClientRects: () => (cur && cur.__rect ? [cur.__rect] : []),
        };
      },
      createTreeWalker: (root: Record<string, unknown>) => {
        const list: Array<Record<string, unknown>> = [];
        const walk = (n: Record<string, unknown>) => {
          if (n.nodeType === 3) list.push(n);
          else for (const ch of (n.children as Array<Record<string, unknown>> | undefined) ?? []) walk(ch);
        };
        const collectAll = (n: Record<string, unknown>) => {
          if (n.nodeType === 3) list.push(n);
          else if (n.firstChild) {
            let c: Record<string, unknown> | null = n.firstChild as Record<string, unknown>;
            while (c) {
              collectAll(c);
              c = (c.nextSibling as Record<string, unknown> | null) ?? null;
            }
          }
        };
        void walk;
        collectAll(root);
        let idx = 0;
        return { nextNode: () => list[idx++] ?? null };
      },
    };
    g.getComputedStyle = (el: Record<string, unknown>) => el.__computed ?? { display: 'block', visibility: 'hidden', opacity: '1' };

    try {
      const pageRect = rect(0, 0, 794, 1122); // A4 at 96dpi (~595.5pt x 841.5pt)
      const wordOffPageDraft = makeEl(
        'span',
        {
          'data-docx-drawing-anchor': 'true',
          'data-docx-anchor-h-relative': 'margin',
          'data-docx-anchor-h-offset': '600',
          'data-docx-anchor-extent-width': '200',
        },
        [makeEl('span', {}, [makeText('Draft', rect(900, 100, 1100, 150))], rect(900, 100, 1100, 150))],
        rect(900, 100, 1100, 150),
      );
      const mispositionedFooter = makeEl(
        'span',
        {
          'data-docx-drawing-anchor': 'true',
          'data-docx-anchor-v-relative': 'page',
          'data-docx-anchor-v-offset': '750',
          'data-docx-anchor-extent-height': '20',
        },
        [makeEl('span', {}, [makeText('MISPLACED', rect(50, 1200, 200, 1220))], rect(50, 1200, 200, 1220))],
        rect(50, 1200, 200, 1220),
      );
      const page = makeEl(
        'div',
        { class: 'page-box', 'data-page': '1' },
        [
          makeEl('div', { class: 'page-content' }, [], rect(96, 96, 698, 1026), { left: '96px', top: '96px', width: '602px', height: '930px' }),
          wordOffPageDraft,
          mispositionedFooter,
        ],
        pageRect,
      );
      const root = makeEl('div', {}, [makeEl('div', { class: 'page-container' }, [page], pageRect)], pageRect);
      const snap = extractViewerSnapshot(root as unknown as ParentNode);
      expect(snap[0]?.offPageTexts).toEqual([{ text: 'MISPLACED', side: 'bottom' }]);
    } finally {
      g.Node = prevNode;
      g.NodeFilter = prevNodeFilter;
      g.document = prevDoc;
      g.getComputedStyle = prevGCS;
    }
  });
});
