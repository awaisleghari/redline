import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import { compareDocuments, initialize } from 'docxodus/core';
import JSZip from 'jszip';
import { beforeAll, describe, expect, it } from 'vitest';
import {
  buildPdfInsightsDoc,
  buildWordInsightsDoc,
  findJumpElement,
} from '../../src/app/legal-insights-adapter';
import {
  analyzeLegalInsights,
  extractWordFieldRefs,
  formatFiguresDigestMarkdown,
  formatFiguresDigestPlainText,
  formatFullInsightsMarkdown,
  formatFullInsightsPlainText,
  fromPdfCompareOutput,
  fromStaticRedlineDocx,
  type IntelBlock,
} from '../../src/producer/legal-intel';
import { makeStaticRedline } from '../../src/producer/make-static-redline';
import type { PdfCompareOutput } from '../../src/producer/pdf-protocol';
import { REVISION_AUTHOR } from '../../src/producer/protocol';

beforeAll(async () => {
  await initialize();
});

async function makeZipDocx(documentXml: string, footnotesXml?: string): Promise<Uint8Array> {
  const z = new JSZip();
  z.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  ${footnotesXml ? '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' : ''}
</Types>`,
  );
  z.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`,
  );
  z.file('word/document.xml', documentXml);
  if (footnotesXml) z.file('word/footnotes.xml', footnotesXml);
  return z.generateAsync({ type: 'uint8array' });
}

describe('extractWordFieldRefs', () => {
  it('detects missing REF/NOTEREF bookmarks and cached Word errors while passing valid bookmarks and ignoring PAGEREF _Toc*', async () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:bookmarkStart w:id="0" w:name="_RefValid"/>
      <w:r><w:t>Section 4.1 Fees</w:t></w:r>
      <w:bookmarkEnd w:id="0"/>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Valid ref: </w:t></w:r>
      <w:fldSimple w:instr=" REF _RefValid \\h ">
        <w:r><w:t>Section 4.1</w:t></w:r>
      </w:fldSimple>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Broken simple: </w:t></w:r>
      <w:fldSimple w:instr=" REF _RefDeleted \\h ">
        <w:r><w:t>Section 7.3</w:t></w:r>
      </w:fldSimple>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Broken complex: </w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> REF _RefMissing </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>Error! Reference source not found.</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Broken note: </w:t></w:r>
      <w:fldSimple w:instr=" NOTEREF _RefNoteGone ">
        <w:r><w:t>1</w:t></w:r>
      </w:fldSimple>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">TOC entry: </w:t></w:r>
      <w:fldSimple w:instr=" PAGEREF _Toc99999 \\h ">
        <w:r><w:t>12</w:t></w:r>
      </w:fldSimple>
    </w:p>
    <w:sectPr/>
  </w:body>
</w:document>`;

    const bytes = await makeZipDocx(docXml);
    const refs = await extractWordFieldRefs(bytes);

    expect(refs).toHaveLength(4); // PAGEREF _Toc99999 ignored
    const byTarget = new Map(refs.map((r) => [r.targetName, r]));
    expect(byTarget.get('_RefValid')).toMatchObject({ missingTarget: false, hasCachedError: false, kind: 'REF' });
    expect(byTarget.get('_RefDeleted')).toMatchObject({ missingTarget: true, hasCachedError: false, kind: 'REF' });
    expect(byTarget.get('_RefMissing')).toMatchObject({ missingTarget: true, hasCachedError: true, kind: 'REF' });
    expect(byTarget.get('_RefNoteGone')).toMatchObject({ missingTarget: true, hasCachedError: false, kind: 'NOTEREF' });
  });
});

describe('fromPdfCompareOutput', () => {
  it('assigns sequential stopIds matching pdf-flowing-view.ts and analyzes body, table, and footnote changes', () => {
    const diff: PdfCompareOutput = {
      orig_tokens: 40,
      mod_tokens: 42,
      body_hunks: [],
      footnote_hunks: [],
      counts: { insertions: 2, deletions: 2, moves: 0 },
      page_map: [{ orig_page: 1, mod_page: 1, kind: 'matched' }],
      body_blocks: [
        {
          id: 0,
          kind: 'Heading',
          level: 1,
          stream: 'body',
          hunks: [{ op: 'equal', stream: 'body', text: 'Section 1.1 Definitions', normalized: 'section 1.1 definitions', token_count: 3, orig_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }] }],
        },
        {
          id: 1,
          kind: 'Paragraph',
          stream: 'body',
          hunks: [
            { op: 'equal', stream: 'body', text: '"Material Adverse Effect" means any', normalized: '', token_count: 5, orig_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }] },
            { op: 'delete', stream: 'body', text: 'material', normalized: 'material', token_count: 1, orig_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [] },
            { op: 'insert', stream: 'body', text: 'significant', normalized: 'significant', token_count: 1, orig_boxes: [], mod_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }] },
            { op: 'equal', stream: 'body', text: 'change.', normalized: 'change.', token_count: 2, orig_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [{ page: 1, x: 0, y: 0, w: 10, h: 10 }] },
          ],
        },
        {
          id: 2,
          kind: 'TableRow',
          stream: 'body',
          hunks: [],
          cells: [
            [{ op: 'equal', stream: 'body', text: 'Liability Cap', normalized: 'liability cap', token_count: 2, orig_boxes: [{ page: 2, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [{ page: 2, x: 0, y: 0, w: 10, h: 10 }] }],
            [
              { op: 'delete', stream: 'body', text: '$100,000', normalized: '$100,000', token_count: 1, orig_boxes: [{ page: 2, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [] },
              { op: 'insert', stream: 'body', text: '$250,000', normalized: '$250,000', token_count: 1, orig_boxes: [], mod_boxes: [{ page: 2, x: 0, y: 0, w: 10, h: 10 }] },
            ],
          ],
        },
        {
          id: 3,
          kind: 'Paragraph',
          stream: 'body',
          hunks: [{ op: 'equal', stream: 'body', text: 'No Material Adverse Effect has occurred. See Section 9.9.', normalized: '', token_count: 9, orig_boxes: [{ page: 3, x: 0, y: 0, w: 10, h: 10 }], mod_boxes: [{ page: 3, x: 0, y: 0, w: 10, h: 10 }] }],
        },
      ],
      footnote_blocks: [],
    };

    const stopPageMap = new Map<number, number>([
      [1, 2],
      [2, 2],
      [3, 3],
      [4, 3],
    ]);
    const doc = fromPdfCompareOutput(diff, {
      stopPageMap,
      meta: { originalName: 'a.pdf', modifiedName: 'b.pdf', comparedAt: '2026-12-21', pairKind: 'pdf-pdf' },
    });

    const report = analyzeLegalInsights(doc);
    expect(report.figures).toHaveLength(1);
    expect(report.figures[0]).toMatchObject({ before: '$100,000', after: '$250,000', category: 'currency', page: 3 });
    expect(report.figures[0]!.jump.stopId).toBe(4);
    expect(report.definedTerms).toHaveLength(1);
    expect(report.definedTerms[0]!.term).toBe('Material Adverse Effect');
    expect(report.definedTerms[0]!.usageCount).toBe(1);
    // There was no Section 9.9 before either, so it is told of apart from what this revision broke.
    expect(report.crossRefs).toHaveLength(0);
    expect(report.unfoundBefore).toHaveLength(1);
    expect(report.unfoundBefore[0]).toMatchObject({ targetKey: 'section:9.9', severity: 'error', reasonKind: 'broken' });
    expect(report.counts).toMatchObject({
      figures: 1,
      definedTerms: 1,
      definedTermUsages: 1,
      crossRefs: 0,
      crossRefErrors: 0,
      crossRefWarnings: 0,
      total: 2,
    });
  });
});

describe('fromStaticRedlineDocx (real Word <-> Word pipeline)', () => {
  it('detects figure, duration, defined-term ripple, and deleted-section reference from a real docxodus + makeStaticRedline output', async () => {
    const buildDoc = async (isMod: boolean): Promise<Uint8Array> => {
      const children: Paragraph[] = [
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Section 1.1 Definitions')] }),
        new Paragraph({
          children: [
            new TextRun(
              isMod
                ? '"Material Adverse Effect" means any event that materially and adversely impairs the Business.'
                : '"Material Adverse Effect" means any event that materially impairs the Business.',
            ),
          ],
        }),
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Section 2.1 Liability and Payment')] }),
        new Paragraph({
          children: [
            new TextRun(
              isMod
                ? 'Total liability shall not exceed $500,000 and invoices are payable within 15 Business Days. No Material Adverse Effect shall have occurred.'
                : 'Total liability shall not exceed $300,000 and invoices are payable within 30 days. No Material Adverse Effect shall have occurred.',
            ),
          ],
        }),
      ];
      if (!isMod) {
        children.push(
          new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Section 3.1 Transition Services')] }),
          new Paragraph({ children: [new TextRun('Supplier shall provide transition services.')] }),
        );
      }
      children.push(
        new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun('Section 4.1 Survival')] }),
        new Paragraph({
          children: [new TextRun('Obligations under Section 3.1 and relating to any Material Adverse Effect survive closing.')],
        }),
      );
      const doc = new Document({ sections: [{ children }] });
      return Packer.toBuffer(doc).then((b) => new Uint8Array(b));
    };

    const orig = await buildDoc(false);
    const mod = await buildDoc(true);
    const tracked = await compareDocuments(orig, mod, { authorName: REVISION_AUTHOR });
    const { docx: staticDocx } = await makeStaticRedline(tracked, orig, {
      originalName: 'orig.docx',
      modifiedName: 'mod.docx',
      comparedAt: '2026-12-21',
    });

    const insightsDoc = await fromStaticRedlineDocx(staticDocx, {
      meta: { originalName: 'orig.docx', modifiedName: 'mod.docx', comparedAt: '2026-12-21', pairKind: 'docx-docx' },
    });
    const report = analyzeLegalInsights(insightsDoc);

    expect(report.figures.some((f) => f.category === 'currency' && f.before?.includes('300,000') && f.after?.includes('500,000'))).toBe(true);
    expect(report.figures.some((f) => f.category === 'duration' && f.before?.includes('30 days') && f.after?.includes('15 Business Days'))).toBe(true);
    expect(report.definedTerms.some((t) => t.term === 'Material Adverse Effect' && t.status === 'modified' && t.usageCount === 2)).toBe(true);
    expect(report.crossRefs.some((x) => x.targetKey === 'section:3.1' && x.severity === 'error' && x.reasonKind === 'broken')).toBe(true);
  });
});

describe('format-digest', () => {
  it('formats plain text and markdown digests and clean empty states', () => {
    const emptyReport = analyzeLegalInsights({ blocks: [] });
    expect(formatFiguresDigestPlainText(emptyReport)).toMatch(/no dollar amounts/i);
    expect(formatFiguresDigestMarkdown(emptyReport)).toMatch(/no dollar amounts/i);
    expect(formatFullInsightsPlainText(emptyReport)).toMatch(/no findings/i);
    expect(formatFullInsightsMarkdown(emptyReport)).toMatch(/no findings/i);

    const blocks: IntelBlock[] = [
      { index: 0, kind: 'heading', page: 2, spans: [{ op: 'equal', text: 'Section 5.1 Cap' }] },
      {
        index: 1,
        kind: 'paragraph',
        page: 2,
        spans: [
          { op: 'equal', text: 'Cap is ' },
          { op: 'delete', text: '$1,000,000', stopId: 1 },
          { op: 'insert', text: '$2,000,000', stopId: 2 },
          { op: 'equal', text: '.' },
        ],
      },
    ];
    const report = analyzeLegalInsights({
      blocks,
      meta: { originalName: 'Draft v1.docx', modifiedName: 'Draft v2.docx', comparedAt: '2026-12-21' },
    });
    expect(formatFiguresDigestPlainText(report)).toContain('$1,000,000 → $2,000,000');
    expect(formatFiguresDigestMarkdown(report)).toContain('| Section 5.1');
    expect(formatFullInsightsMarkdown(report)).toContain('Figures & Dates');
    expect(formatFullInsightsPlainText(report)).toContain('Draft v1.docx');
  });
});

describe('src/app/legal-insights-adapter DOM helpers', () => {
  it('extracts Word blocks from lightweight DOM stubs and resolves findJumpElement by stopId and fallback text', async () => {
    function makeEl(
      tag: string,
      opts: {
        cls?: string;
        attrs?: Record<string, string>;
        text?: string;
        children?: MockNode[];
      } = {},
    ): MockEl {
      const el: MockEl = {
        nodeType: 1,
        localName: tag.toLowerCase(),
        tagName: tag.toUpperCase(),
        className: opts.cls ?? '',
        classList: {
          contains: (name: string) => (opts.cls ?? '').split(/\s+/).includes(name),
        },
        attributes: opts.attrs ?? {},
        childNodes: [],
        textContent: opts.text ?? '',
        getAttribute: (name: string) => el.attributes[name] ?? null,
        closest: (selector: string) => {
          const selectors = selector.split(',').map((s) => s.trim());
          let cur: MockEl | null = el;
          while (cur) {
            if (selectors.some((sel) => matchesSimple(cur!, sel))) return cur;
            cur = cur.parentElement;
          }
          return null;
        },
        querySelector: (selector: string) => findAll(el, selector)[0] ?? null,
        querySelectorAll: (selector: string) => findAll(el, selector),
        parentElement: null,
      };
      if (opts.text) {
        el.childNodes.push({ nodeType: 3, nodeValue: opts.text, parentElement: el });
      }
      for (const ch of opts.children ?? []) {
        ch.parentElement = el;
        el.childNodes.push(ch);
      }
      el.textContent = el.childNodes
        .map((c) => (c.nodeType === 3 ? c.nodeValue : c.textContent))
        .join('');
      return el;
    }

    type MockText = { nodeType: 3; nodeValue: string; parentElement: MockEl | null };
    type MockEl = {
      nodeType: 1;
      localName: string;
      tagName: string;
      className: string;
      classList: { contains: (n: string) => boolean };
      attributes: Record<string, string>;
      childNodes: MockNode[];
      textContent: string;
      getAttribute: (n: string) => string | null;
      closest: (s: string) => MockEl | null;
      querySelector: (s: string) => MockEl | null;
      querySelectorAll: (s: string) => MockEl[];
      parentElement: MockEl | null;
    };
    type MockNode = MockText | MockEl;

    function matchesSimple(el: MockEl, sel: string): boolean {
      const chgMatch = /^\[data-chg="([^"]+)"\]$/.exec(sel);
      if (chgMatch) return el.attributes['data-chg'] === chgMatch[1];
      if (sel === '[data-chg]') return 'data-chg' in el.attributes;
      if (sel === '[data-legend]') return 'data-legend' in el.attributes;
      if (sel === '[data-page]') return 'data-page' in el.attributes;
      if (sel.startsWith('.')) return el.classList.contains(sel.slice(1));
      return el.localName === sel.toLowerCase();
    }

    function findAll(root: MockEl, selector: string): MockEl[] {
      const out: MockEl[] = [];
      const selectors = selector.split(',').map((s) => s.trim());
      const walk = (node: MockEl): void => {
        for (const ch of node.childNodes) {
          if (ch.nodeType !== 1) continue;
          if (selectors.some((sel) => matchesSimple(ch, sel))) out.push(ch);
          walk(ch);
        }
      };
      walk(root);
      return out;
    }

    const coverBox = makeEl('div', {
      cls: 'page-box rl-cover',
      attrs: { 'data-page': '1' },
      children: [makeEl('p', { text: 'Inserted text $999,999', attrs: { 'data-legend': '' } })],
    });
    const delSpan = makeEl('span', { cls: 'rl-del', attrs: { 'data-chg': '1' }, text: '$100,000' });
    const insSpan = makeEl('span', { cls: 'rl-ins', attrs: { 'data-chg': '2' }, text: '$250,000' });
    const bodyP = makeEl('p', {
      children: [
        { nodeType: 3, nodeValue: 'Cap is ', parentElement: null },
        delSpan,
        { nodeType: 3, nodeValue: ' ', parentElement: null },
        insSpan,
        { nodeType: 3, nodeValue: '.', parentElement: null },
      ],
    });
    const unchangedP = makeEl('p', { text: 'Subject to the Material Adverse Effect clause.' });
    const page2 = makeEl('div', {
      cls: 'page-box',
      attrs: { 'data-page': '2' },
      children: [
        makeEl('h2', { text: 'Section 2.1 Caps' }),
        bodyP,
        unchangedP,
      ],
    });
    const root = makeEl('div', { children: [coverBox, page2] });

    const doc = await buildWordInsightsDoc(root as unknown as ParentNode, {
      meta: { pairKind: 'docx-docx' },
    });
    const report = analyzeLegalInsights(doc);
    expect(report.figures).toHaveLength(1);
    expect(report.figures[0]).toMatchObject({ before: '$100,000', after: '$250,000', page: 2 });

    expect(findJumpElement(root as unknown as ParentNode, report.figures[0]!.jump)).toBe(insSpan);
    expect(
      findJumpElement(root as unknown as ParentNode, {
        blockIndex: 2,
        page: 2,
        highlightText: 'Material Adverse Effect',
      }),
    ).toBe(unchangedP);

    // Also test buildPdfInsightsDoc reads stopId -> page mapping from viewerRoot
    const pdfDoc = await buildPdfInsightsDoc(
      {
        orig_tokens: 2,
        mod_tokens: 2,
        body_hunks: [],
        footnote_hunks: [],
        counts: { insertions: 1, deletions: 1, moves: 0 },
        page_map: [],
        body_blocks: [
          {
            id: 0,
            kind: 'Paragraph',
            stream: 'body',
            hunks: [
              { op: 'delete', stream: 'body', text: '$100,000', normalized: '', token_count: 1, orig_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }], mod_boxes: [] },
              { op: 'insert', stream: 'body', text: '$250,000', normalized: '', token_count: 1, orig_boxes: [], mod_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }] },
            ],
          },
        ],
        footnote_blocks: [],
      },
      { viewerRoot: root as unknown as ParentNode },
    );
    expect(pdfDoc.blocks[0]!.page).toBe(2);
  });
});

describe('performance safeguard', () => {
  it('analyzes a synthetic 400-clause (~120 KB) contract in under 500 ms', () => {
    const blocks: IntelBlock[] = [];
    let stop = 1;
    for (let i = 1; i <= 400; i++) {
      blocks.push({
        index: blocks.length,
        kind: 'heading',
        page: Math.ceil(i / 4),
        spans: [{ op: 'equal', text: `Section ${i}.1 Standard Commercial Clause ${i}` }],
      });
      const edited = i % 25 === 0;
      blocks.push({
        index: blocks.length,
        kind: 'paragraph',
        page: Math.ceil(i / 4),
        spans: edited
          ? [
              { op: 'equal', text: `The Supplier shall indemnify the Customer against any Material Adverse Effect up to ` },
              { op: 'delete', text: '$1,000,000', stopId: stop++ },
              { op: 'insert', text: '$2,000,000', stopId: stop++ },
              { op: 'equal', text: ` within 30 days pursuant to Section ${Math.max(1, i - 1)}.1 of this Agreement.` },
            ]
          : [
              {
                op: 'equal',
                text: `The Supplier shall maintain commercially reasonable insurance and deliver notice regarding any Material Adverse Effect within 30 days in accordance with Section ${Math.max(1, i - 1)}.1 of this Agreement. This covenant continues in full force and effect throughout the entire Term of this Agreement without limitation.`,
              },
            ],
      });
    }

    const start = performance.now();
    const report = analyzeLegalInsights({ blocks });
    const elapsedMs = performance.now() - start;

    expect(report.figures.length).toBeGreaterThanOrEqual(16);
    expect(elapsedMs).toBeLessThan(500);
  });
});
