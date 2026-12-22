import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { buildWordInsightsDoc, findJumpElement } from '../../src/app/legal-insights-adapter';
import { analyzeLegalInsights, extractWordFieldRefs, fromPdfCompareOutput, fromStaticRedlineDocx } from '../../src/producer/legal-intel';
import { annotateClauseLabels, projectBlockText } from '../../src/producer/legal-intel/context';
import { auditCrossReferences } from '../../src/producer/legal-intel/cross-refs';
import { extractDefinedTermRipples } from '../../src/producer/legal-intel/defined-terms';
import { extractFigureChanges } from '../../src/producer/legal-intel/figures-digest';
import type { IntelBlock, WordFieldRef } from '../../src/producer/legal-intel/types';

describe('Code Review Regression Tests (Critical + Important)', () => {
  it('CRITICAL #1: projectBlockText preserves exact split-token boundaries without injecting mid-token spaces', () => {
    const proj1 = projectBlockText({
      index: 0,
      kind: 'paragraph',
      page: 1,
      spans: [
        { op: 'equal', text: 'Cap is $5,' },
        { op: 'delete', text: '000', stopId: 1 },
        { op: 'insert', text: '500', stopId: 2 },
        { op: 'equal', text: ' and ' },
        { op: 'equal', text: 'Buyer' },
        { op: 'equal', text: "'s " },
        { op: 'delete', text: '1', stopId: 3 },
        { op: 'insert', text: '2', stopId: 4 },
        { op: 'equal', text: '0%.' },
      ],
    });
    expect(proj1.originalText).toBe("Cap is $5,000 and Buyer's 10%.");
    expect(proj1.modifiedText).toBe("Cap is $5,500 and Buyer's 20%.");

    const figures = extractFigureChanges(
      annotateClauseLabels([
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'equal', text: 'Cap is $5,' },
            { op: 'delete', text: '000', stopId: 1 },
            { op: 'insert', text: '500', stopId: 2 },
            { op: 'equal', text: ' and ' },
            { op: 'delete', text: '1', stopId: 3 },
            { op: 'insert', text: '2', stopId: 4 },
            { op: 'equal', text: '0%.' },
          ],
        },
      ]),
    );
    expect(figures.map((f) => [f.category, f.before, f.after])).toEqual([
      ['currency', '$5,000', '$5,500'],
      ['percentage', '10%', '20%'],
    ]);
  });

  it('CRITICAL #2 + IMPORTANT #13/#15: DOM adapter avoids double-extracting li/blockquote <p>, handles <br> & <td> separators, and aligns blockIndex', async () => {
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

    const matchesSimple = (el: MockEl, sel: string): boolean => {
      const chgMatch = /^\[data-chg="([^"]+)"\]$/.exec(sel);
      if (chgMatch) return el.attributes['data-chg'] === chgMatch[1];
      if (sel === '[data-chg]') return 'data-chg' in el.attributes;
      if (sel === '[data-legend]') return 'data-legend' in el.attributes;
      if (sel === '[data-footnote-id]') return 'data-footnote-id' in el.attributes;
      if (sel === '[data-hf-type]') return 'data-hf-type' in el.attributes;
      if (sel.startsWith('.')) return el.classList.contains(sel.slice(1));
      return el.localName === sel.toLowerCase();
    };
    const findAll = (root: MockEl, selector: string): MockEl[] => {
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
    };
    const makeEl = (tag: string, opts: { cls?: string; attrs?: Record<string, string>; text?: string; children?: MockNode[] } = {}): MockEl => {
      const el: MockEl = {
        nodeType: 1,
        localName: tag.toLowerCase(),
        tagName: tag.toUpperCase(),
        className: opts.cls ?? '',
        classList: { contains: (n) => (opts.cls ?? '').split(/\s+/).includes(n) },
        attributes: opts.attrs ?? {},
        childNodes: [],
        textContent: '',
        getAttribute: (n) => el.attributes[n] ?? null,
        closest: (selector) => {
          const selectors = selector.split(',').map((s) => s.trim());
          let cur: MockEl | null = el;
          while (cur) {
            if (selectors.some((sel) => matchesSimple(cur!, sel))) return cur;
            cur = cur.parentElement;
          }
          return null;
        },
        querySelector: (s) => findAll(el, s)[0] ?? null,
        querySelectorAll: (s) => findAll(el, s),
        parentElement: null,
      };
      if (opts.text) el.childNodes.push({ nodeType: 3, nodeValue: opts.text, parentElement: el });
      for (const ch of opts.children ?? []) {
        ch.parentElement = el;
        el.childNodes.push(ch);
      }
      el.textContent = el.childNodes.map((c) => (c.nodeType === 3 ? c.nodeValue : c.textContent)).join('');
      return el;
    };

    const liP = makeEl('p', {
      children: [
        { nodeType: 3, nodeValue: 'Cap is ', parentElement: null },
        makeEl('span', { cls: 'rl-del', attrs: { 'data-chg': '1' }, text: '$100,000' }),
        { nodeType: 3, nodeValue: ' ', parentElement: null },
        makeEl('span', { cls: 'rl-ins', attrs: { 'data-chg': '2' }, text: '$500,000' }),
        { nodeType: 3, nodeValue: '.', parentElement: null },
      ],
    });
    const li = makeEl('li', { children: [liP] });
    const emptyP = makeEl('p', { text: '   ' });
    const brP = makeEl('p', {
      children: [
        { nodeType: 3, nodeValue: 'Line 1', parentElement: null },
        makeEl('br'),
        { nodeType: 3, nodeValue: 'Line 2', parentElement: null },
      ],
    });
    const tr = makeEl('tr', {
      children: [
        makeEl('td', { text: 'Term' }),
        makeEl('td', { text: '30 days' }),
      ],
    });
    const page1 = makeEl('div', {
      cls: 'page-box',
      attrs: { 'data-page': '1' },
      children: [emptyP, li, brP, tr],
    });
    const root = makeEl('div', { children: [page1] });

    const doc = await buildWordInsightsDoc(root as unknown as ParentNode);
    const report = analyzeLegalInsights(doc);
    // Must count ONCE, not twice for li > p
    expect(report.figures).toHaveLength(1);
    expect(doc.blocks.some((b) => b.spans.map((s) => s.text).join('').includes('Line 1 Line 2'))).toBe(true);
    expect(doc.blocks.some((b) => b.spans.map((s) => s.text).join('').includes('Term | 30 days'))).toBe(true);
    // Empty block skipped so blockIndex aligns with findJumpElement
    expect(findJumpElement(root as unknown as ParentNode, { blockIndex: 1, page: 1 })).toBe(brP);
  });

  it('CRITICAL #3 & #4: cross-refs avoid Roman-word false positives and lowercase "of the" exclusions', () => {
    const issues = auditCrossReferences(
      annotateClauseLabels([
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            {
              op: 'equal',
              text: 'Please review section id, clause civil, Section LLC, and Section 7.3 of the above agreement.',
            },
          ],
        },
        {
          index: 1,
          kind: 'paragraph',
          page: 2,
          spans: [{ op: 'equal', text: 'Comply with Section 409A of the Internal Revenue Code.' }],
        },
      ]),
    );
    expect(issues.map((i) => i.targetKey)).toEqual(['section:7.3']);
  });

  it('IMPORTANT #1–#4: figures-digest handles French prefix currency, b.p., numeral-first durations, comma ratios, and ignores clock times/page ranges', () => {
    const hits = extractFigureChanges(
      annotateClauseLabels([
        {
          index: 0,
          kind: 'paragraph',
          page: 1,
          spans: [
            { op: 'equal', text: 'Prix ' },
            { op: 'delete', text: 'EUR 2,5 millions', stopId: 1 },
            { op: 'insert', text: 'EUR 3,0 millions', stopId: 2 },
            { op: 'equal', text: '; spread ' },
            { op: 'delete', text: '50 b.p.,', stopId: 3 },
            { op: 'insert', text: '75 b.p.,', stopId: 4 },
            { op: 'equal', text: ' délai ' },
            { op: 'delete', text: '30 (thirty) days', stopId: 5 },
            { op: 'insert', text: '60 (sixty) days', stopId: 6 },
            { op: 'equal', text: '; durée ' },
            { op: 'delete', text: '1,5 mois', stopId: 7 },
            { op: 'insert', text: '2,5 mois', stopId: 8 },
            { op: 'equal', text: '; ratio ' },
            { op: 'delete', text: '3,5x', stopId: 9 },
            { op: 'insert', text: '4,0×', stopId: 10 },
            { op: 'equal', text: '; AC$100 untouched; meeting at ' },
            { op: 'delete', text: '5:00 p.m.', stopId: 11 },
            { op: 'insert', text: '6:00 p.m.', stopId: 12 },
            { op: 'equal', text: ' on pages ' },
            { op: 'delete', text: '1 to 10', stopId: 13 },
            { op: 'insert', text: '1 to 12', stopId: 14 },
            { op: 'equal', text: '.' },
          ],
        },
      ]),
    );
    expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
      ['currency', 'EUR 2,5 millions', 'EUR 3,0 millions'],
      ['percentage', '50 b.p.', '75 b.p.'],
      ['duration', '30 (thirty) days', '60 (sixty) days'],
      ['duration', '1,5 mois', '2,5 mois'],
      ['threshold', '3,5x', '4,0×'],
    ]);
  });

  it('IMPORTANT #5–#7: defined-terms reconcile moved defs, parse French l\'« », use Unicode boundaries, and report clauseCount accurately', () => {
    const blocks: IntelBlock[] = [
      { index: 0, kind: 'paragraph', page: 1, spans: [{ op: 'move_from', text: '"Legacy Term" means any loss.', stopId: 1 }] },
      { index: 1, kind: 'paragraph', page: 2, spans: [{ op: 'move_to', text: '"Legacy Term" means any direct loss.', stopId: 2 }] },
      {
        index: 2,
        kind: 'paragraph',
        page: 2,
        spans: [
          { op: 'equal', text: "Société Beta (ci-après l'« Acheteur ») paie " },
          { op: 'delete', text: '$100', stopId: 3 },
          { op: 'insert', text: '$200', stopId: 4 },
          { op: 'equal', text: '.' },
        ],
      },
      { index: 3, kind: 'paragraph', page: 3, spans: [{ op: 'equal', text: 'The Legacy Term and Legacy Term apply. Acté.' }] },
      { index: 4, kind: 'paragraph', page: 3, spans: [{ op: 'equal', text: 'L\'Acheteur confirme.' }] },
    ];
    const ripples = extractDefinedTermRipples(annotateClauseLabels(blocks));
    const legacy = ripples.find((r) => r.term === 'Legacy Term');
    expect(legacy?.status).toBe('modified');
    expect(legacy?.usageCount).toBe(2);
    expect(legacy?.usages).toHaveLength(1);

    const report = analyzeLegalInsights({ blocks });
    expect(report.digest.fullPlainText).toContain('used in 1 other clause');
  });

  it('IMPORTANT #8: cross-refs avoid false shift warnings when two clauses share the same generic title', () => {
    const issues = auditCrossReferences(
      annotateClauseLabels([
        { index: 0, kind: 'heading', page: 1, spans: [{ op: 'equal', text: 'Section 1.1 Payment' }] },
        { index: 1, kind: 'heading', page: 2, spans: [{ op: 'delete', text: 'Section 2.1', stopId: 1 }, { op: 'insert', text: 'Section 2.1', stopId: 2 }, { op: 'equal', text: ' General Provisions' }] },
        { index: 2, kind: 'heading', page: 3, spans: [{ op: 'equal', text: 'Section 5.1 Payment' }] },
        { index: 3, kind: 'paragraph', page: 4, spans: [{ op: 'equal', text: 'See Section 2.1.' }] },
      ]),
    );
    expect(issues).toEqual([]);
  });

  it('IMPORTANT #10: docx-fields detects French Word error strings and case-insensitive bookmarks', async () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:bookmarkStart w:id="0" w:name="_refcase"/><w:r><w:t>Sec 1</w:t></w:r><w:bookmarkEnd w:id="0"/></w:p>
    <w:p><w:fldSimple w:instr=" REF _RefCase "><w:r><w:t>Sec 1</w:t></w:r></w:fldSimple></w:p>
    <w:p><w:fldSimple w:instr=" REF _RefGoneFr "><w:r><w:t>Erreur ! Source du renvoi introuvable.</w:t></w:r></w:fldSimple></w:p>
    <w:sectPr/>
  </w:body>
</w:document>`;
    const z = new JSZip();
    z.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
    z.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
    z.file('word/document.xml', docXml);
    const refs = await extractWordFieldRefs(await z.generateAsync({ type: 'uint8array' }));
    const byName = new Map(refs.map((r) => [r.targetName, r]));
    expect(byName.get('_RefCase')?.missingTarget).toBe(false);
    expect(byName.get('_RefGoneFr')).toMatchObject({ missingTarget: true, hasCachedError: true });
  });

  it('IMPORTANT #11: fromStaticRedlineDocx does not drop first body paragraph with sectPr when DOCX has no cover', async () => {
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>Important first paragraph worth $500,000.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Second paragraph.</w:t></w:r></w:p>
    <w:sectPr/>
  </w:body>
</w:document>`;
    const z = new JSZip();
    z.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
    z.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
    z.file('word/document.xml', docXml);
    const doc = await fromStaticRedlineDocx(await z.generateAsync({ type: 'uint8array' }));
    expect(doc.blocks.some((b) => b.spans.map((s) => s.text).join('').includes('$500,000'))).toBe(true);
  });

  it('IMPORTANT #16: full digest does not repeat header lines twice and escapes Markdown pipes', () => {
    const report = analyzeLegalInsights({
      blocks: [
        { index: 0, kind: 'heading', page: 1, spans: [{ op: 'equal', text: 'Table A | Pricing' }] },
        { index: 1, kind: 'paragraph', page: 1, spans: [{ op: 'delete', text: '$10', stopId: 1 }, { op: 'insert', text: '$20', stopId: 2 }] },
      ],
      meta: { originalName: 'A.docx', modifiedName: 'B.docx', comparedAt: '2026-12-21' },
    });
    const plainMatches = report.digest.fullPlainText.match(/A\.docx → B\.docx/g) ?? [];
    expect(plainMatches).toHaveLength(1);
    const mdMatches = report.digest.fullMarkdown.match(/A\.docx → B\.docx/g) ?? [];
    expect(mdMatches).toHaveLength(1);
    expect(report.digest.figuresMarkdown).toContain('Table A \\| Pricing');
  });

  it('IMPORTANT: fromPdfCompareOutput preserves inter-word spaces matching pdf-flowing-view.ts', () => {
    const doc = fromPdfCompareOutput({
      orig_tokens: 3,
      mod_tokens: 3,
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
            { op: 'equal', stream: 'body', text: 'The cap is', normalized: '', token_count: 3, orig_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }], mod_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }] },
            { op: 'delete', stream: 'body', text: '$100,000', normalized: '', token_count: 1, orig_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }], mod_boxes: [] },
            { op: 'insert', stream: 'body', text: '$200,000', normalized: '', token_count: 1, orig_boxes: [], mod_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }] },
            { op: 'equal', stream: 'body', text: '.', normalized: '', token_count: 1, orig_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }], mod_boxes: [{ page: 1, x: 0, y: 0, w: 1, h: 1 }] },
          ],
        },
      ],
      footnote_blocks: [],
    });
    const proj = projectBlockText(doc.blocks[0]!);
    expect(proj.originalText).toBe('The cap is $100,000.');
    expect(proj.modifiedText).toBe('The cap is $200,000.');
  });

  it('IMPORTANT #9: unmatched Word field error does not falsely claim page 1 / Preamble block 0', () => {
    const fieldRefs: WordFieldRef[] = [
      {
        kind: 'REF',
        targetName: '_RefEndnoteOnly',
        cachedText: 'Error! Reference source not found.',
        missingTarget: true,
        hasCachedError: true,
        contextText: 'Unique endnote text nowhere in body.',
        part: 'endnote',
      },
    ];
    const issues = auditCrossReferences(
      annotateClauseLabels([
        { index: 0, kind: 'heading', page: 1, spans: [{ op: 'equal', text: 'Title Page' }] },
      ]),
      fieldRefs,
    );
    expect(issues).toHaveLength(1);
    expect(issues[0]!.clauseLabel).toBe('Endnotes');
    expect(issues[0]!.jump.blockIndex).toBe(-1);
  });
});
