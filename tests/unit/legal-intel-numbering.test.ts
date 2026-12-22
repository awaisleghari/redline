/**
 * Contracts number their clauses in many ways, and call them clauses, sections or articles. A reference that is right
 * must never be called broken, whichever way was used.
 */
import { describe, expect, it } from 'vitest';
import { analyzeLegalInsights, formatFiguresDigestPlainText, type IntelBlock } from '../../src/producer/legal-intel';

type Row = string | { heading: string } | { was: string; now: string };
const blocks = (rows: Row[]): IntelBlock[] =>
  rows.map((row, index) => {
    const spans: IntelBlock['spans'] =
      typeof row === 'string'
        ? [{ op: 'equal', text: row, page: 1 }]
        : 'heading' in row
          ? [{ op: 'equal', text: row.heading, page: 1 }]
          : [...(row.was ? [{ op: 'delete' as const, text: row.was, stopId: index + 1, page: 1 }] : []), ...(row.now ? [{ op: 'insert' as const, text: row.now, stopId: index + 1, page: 1 }] : [])];
    return { index, kind: typeof row === 'object' && 'heading' in row ? 'heading' : 'paragraph', page: 1, spans };
  });
const found = (rows: Row[]): string[] => analyzeLegalInsights({ blocks: blocks(rows) }).crossRefs.map((one) => one.reason);

describe('references to clauses, however they are numbered', () => {
  it('finds a clause numbered without a word, called clause, section or article', () => {
    const contract = [{ heading: '4. Payment' }, '4.1 The Customer shall pay.', '4.2 Interest runs daily.', '(a) at the base rate; and', '(b) from the due date.'];
    expect(found([...contract, 'Subject to clause 4.2, clause 4 and clauses 4.1 and 4.2.', 'See clause 4.2(b), section 4.1 and Article 4.'])).toEqual([]);
    expect(found([...contract, 'See clause 4.2(c) and clause 4.3.'])).toEqual(['No Clause 4.2(c) was found in the modified document.', 'No Clause 4.3 was found in the modified document.']);
  });

  it('finds a clause that has no heading style, or only its sub-clauses', () => {
    expect(found(['1. Payment', 'The Buyer pays.', '2. The Seller sells the Goods to the Buyer on the terms of this Agreement.', '7.1 One thing.', 'See Section 1, Section 2 and Section 7.'])).toEqual([]);
    expect(found([{ heading: 'ARTICLE IV PAYMENT' }, '4.1 The Buyer pays.', 'See Article 4 and Section 4.'])).toEqual([]);
  });

  it('still reports a clause that went, and one that took its number, in the word the reference uses', () => {
    const rows: Row[] = ['5. Liability', 'Subject to clause 6, liability is limited.', { was: '6. Indemnity', now: '' }, { was: '7. Term', now: '6. Term' }, 'It ends in June.'];
    expect(found(rows)).toEqual(['Clause 7 was renumbered to Clause 6 in this turn; confirm this reference still points to the intended clause.']);
    expect(found([...rows, 'See clause 7.'])).toContain('Clause 7 was deleted in this turn.');
  });

  it('sees the renumbering when the redline holds the new heading in two paragraphs', () => {
    const spans = (...parts: [IntelBlock['spans'][number]['op'], string][]): IntelBlock['spans'] => parts.map(([op, text], n) => ({ op, text, stopId: op === 'equal' ? undefined : n + 1, page: 1 }));
    const split: IntelBlock[] = [
      { index: 0, kind: 'paragraph', page: 1, spans: spans(['equal', 'Subject to clause 6, liability is limited.']) },
      { index: 1, kind: 'paragraph', page: 1, spans: spans(['equal', '6. '], ['delete', 'Indemnity']) },
      { index: 2, kind: 'paragraph', page: 1, spans: spans(['delete', 'The Provider will indemnify the Client.']) },
      { index: 3, kind: 'paragraph', page: 1, spans: spans(['delete', '7. '], ['equal', 'Term']) },
    ];
    expect(analyzeLegalInsights({ blocks: split }).crossRefs.map((one) => one.reason)).toEqual(['Clause 7 was renumbered to Clause 6 in this turn; confirm this reference still points to the intended clause.']);
  });

  it('says which clause a figure is in when the headings have no style, and does not take a list for clauses', () => {
    const report = analyzeLegalInsights({
      blocks: blocks(['1. Definitions', 'Words have their usual meaning.', '2. Payment', 'The fee is as follows.', '1. First, the deposit.', { was: 'The fee is $50.', now: 'The fee is $60.' }, '30 June 2027', { was: '$5', now: '$6' }]),
    });
    expect(report.figures.map((one) => one.clauseLabel)).toEqual(['Section 2 — Payment', 'Section 2 — Payment']);
  });
});

describe('what an ordinary contract holds that is easily misread', () => {
  const fee = (n: number): Row => ({ was: `The fee for part ${n} is $${n}00.`, now: `The fee for part ${n} is $${n}50.` });
  const labels = (rows: Row[], kinds: Record<number, IntelBlock['kind']> = {}): string[] =>
    analyzeLegalInsights({ blocks: blocks(rows).map((block, i) => ({ ...block, kind: kinds[i] ?? block.kind })) }).figures.filter((one) => one.after).map((one) => one.clauseLabel);

  it('labels a clause rightly after parties, inner lists, page numbers, an unused clause and a gap', () => {
    expect(labels(['(1) ACME LIMITED of London; and', '(2) BETA LIMITED of Leeds.', '1. Definitions', fee(1), '2. Payment', fee(2), '3. Term', fee(3)])).toEqual(['Section 1 — Definitions', 'Section 2 — Payment', 'Section 3 — Term']);
    expect(labels(['1. Services', 'The Provider supplies:', '1. Hosting', '2. Support', '3. Training', '2. Payment', fee(2), '3. Term', fee(3), '4. Liability', fee(4)])).toEqual(['Section 2 — Payment', 'Section 3 — Term', 'Section 4 — Liability']);
    expect(labels(['1. Definitions', fee(1), '2. Payment', fee(2), '3. [Not used]', '4. Liability', fee(4), '10. Term', fee(5)])).toEqual(['Section 1 — Definitions', 'Section 2 — Payment', 'Section 4 — Liability', 'Section 10 — Term']);
    // The numbers 3 and 5 stand at the foot of a page.
    expect(labels(['1. Definitions', '2', fee(1), '3', '2. Payment', fee(2)], { 1: 'running', 3: 'running' })).toEqual(['Section 1 — Definitions', 'Section 2 — Payment']);
    // A list in the last clause has higher numbers than the clause.
    expect(labels(['1. Services', 'Words.', '2. General', 'The parties agree:', '1. to act fairly;', '2. to keep records;', '3. The third thing.', '4. The fourth thing.', fee(9)])).toEqual(['Section 2 — General']);
  });

  it('labels what went with the clause it went from', () => {
    const report = analyzeLegalInsights({ blocks: blocks(['1. Payment', 'Words.', { was: '2. Deposit', now: '' }, { was: 'The deposit is $500.', now: '' }, { was: '3. Term', now: '2. Term' }, fee(3)]) });
    expect(report.figures.map((one) => one.clauseLabel)).toEqual(['Section 2 — Deposit', 'Section 2 — Term']);
  });

  it('never calls these right references broken', () => {
    for (const [there, reference] of [
      ['2A. Data Protection', 'clause 2A'], ['Schedule 1A', 'Schedule 1A'], ['Schedule 1 (Service Levels)', 'Schedule 1'], ['3. [Not used]', 'clause 3'], ['1. payment', 'clause 1'],
    ]) expect(found([there!, 'Words.', `This is subject to ${reference}.`]), reference).toEqual([]);
    expect(found(['1. Payment', 'a) in pounds; and', 'b) without set-off.', 'See clause 1(b).'])).toEqual([]);
    expect(found(['1. Payment', 'a. in pounds; and', 'b. without set-off.', 'See clause 1(b).'])).toEqual([]);
    expect(found(['1. Payment', '1.1 The Buyer shall', '(a) (i) pay; and', '(ii) confirm.', 'See clause 1.1(i) and clause 1.1(a).'])).toEqual([]);
    // Its clause is there and no sub-clause was seen at all: nothing can be said.
    expect(found(['1. Payment', 'The Buyer pays.', 'See clause 1(b).'])).toEqual([]);
  });

  it('does not take a figure or a law for a clause', () => {
    const start = ['1. Data', 'Words.', '2. Term', 'Words.'];
    expect(found([...start, 'It ends under clause 1 and 30 days after notice, or under clause 2, 10 Business Days later, or clause 1 and 5% more.'])).toEqual([]);
    expect(found([...start, 'Article 28 GDPR, Article 6(1)(f) of the GDPR, section 172 Companies Act 2006, section 1 of the Contracts (Rights of Third Parties) Act 1999 and Section 409A of the Code apply.'])).toEqual([]);
    expect(found([...start, 'See clauses 1, 2 and 9.'])).toEqual(['No Clause 9 was found in the modified document.']);
  });

  it('gives no page where none is known', () => {
    const report = analyzeLegalInsights({ blocks: blocks(['1. Payment', fee(1)]) });
    report.figures[0]!.page = 0;
    expect(formatFiguresDigestPlainText(report)).toContain('Section 1 — Payment: $100 → $150');
  });
});
