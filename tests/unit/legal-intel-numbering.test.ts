/**
 * Contracts number their clauses in many ways, and call them clauses, sections or articles. A reference that is right
 * must never be called broken, whichever way was used.
 */
import { describe, expect, it } from 'vitest';
import { analyzeLegalInsights, formatFiguresDigestPlainText, formatFullInsightsPlainText, type IntelBlock } from '../../src/producer/legal-intel';
import { projectBlockText } from '../../src/producer/legal-intel/context';
import { withOriginalNumbers } from '../../src/producer/legal-intel/original-numbers';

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
/** Every reference that was not found or was renumbered, whether or not this revision is the cause. */
const found = (rows: Row[], kind?: IntelBlock['kind']): string[] => {
  const report = analyzeLegalInsights({ blocks: blocks(rows).map((block) => ({ ...block, kind: kind ?? block.kind })) });
  return [...report.crossRefs, ...report.unfoundBefore].map((one) => one.reason);
};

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
    expect(found(rows)).toEqual(['Old Clause 6 was deleted in this turn, and old Clause 7 was renumbered to Clause 6; confirm this reference still points to the intended clause.']);
    // Clause 7 is not gone: it is clause 6 now.
    expect(found([...rows, 'See clause 7.'])).toContain('Old Clause 7 was renumbered to Clause 6 in this turn; confirm this reference still points to the intended clause.');
    expect(found(['5. Liability', 'Subject to clause 6, liability is limited.', { was: '6. Indemnity', now: '' }])).toEqual(['Clause 6 was deleted in this turn.']);
  });

  it('sees the renumbering when the redline holds the new heading in two paragraphs', () => {
    const spans = (...parts: [IntelBlock['spans'][number]['op'], string][]): IntelBlock['spans'] => parts.map(([op, text], n) => ({ op, text, stopId: op === 'equal' ? undefined : n + 1, page: 1 }));
    const split: IntelBlock[] = [
      { index: 0, kind: 'paragraph', page: 1, spans: spans(['equal', 'Subject to clause 6, liability is limited.']) },
      { index: 1, kind: 'paragraph', page: 1, spans: spans(['equal', '6. '], ['delete', 'Indemnity']) },
      { index: 2, kind: 'paragraph', page: 1, spans: spans(['delete', 'The Provider will indemnify the Client.']) },
      { index: 3, kind: 'paragraph', page: 1, spans: spans(['delete', '7. '], ['equal', 'Term']) },
    ];
    expect(analyzeLegalInsights({ blocks: split }).crossRefs.map((one) => one.reason)).toEqual(['Old Clause 6 was deleted in this turn, and old Clause 7 was renumbered to Clause 6; confirm this reference still points to the intended clause.']);
  });

  it('says which clause a figure is in when the headings have no style, and does not take a list for clauses', () => {
    const report = analyzeLegalInsights({
      blocks: blocks(['1. Definitions', 'Words have their usual meaning.', '2. Payment', 'The fee is as follows.', '1. First, the deposit.', { was: 'The fee is $50.', now: 'The fee is $60.' }, '30 June 2027', { was: '$5', now: '$6' }]),
    });
    expect(report.figures.map((one) => one.clauseLabel)).toEqual(['Section 2 — Payment', 'Section 2 — Payment']);
  });
});

describe('clauses that Word counts itself', () => {
  type Part = [number: string, words: string, was?: 'deleted' | 'inserted'];
  /** As the page shows it: the number that a clause has now, or, on a clause that is gone, the number it had. */
  const counted = (parts: Part[]): IntelBlock[] => parts.map(([number, words, was], index) => ({
    index, kind: /^\d+$/.test(number) ? 'heading' : 'paragraph', page: 1,
    spans: [
      ...(!number ? [] : was === 'deleted' ? [{ op: 'delete' as const, text: `${number} `, isOldNumber: true }] : [{ op: 'equal' as const, text: `${number} `, isAutoNumber: true }]),
      { op: was === 'deleted' ? 'delete' as const : was === 'inserted' ? 'insert' as const : 'equal' as const, text: words, stopId: was ? index + 1 : undefined },
    ],
  }));
  const originals = (parts: Part[]): string[] => withOriginalNumbers(counted(parts)).map((block) => /^(?:ARTICLE )?\S*/.exec(projectBlockText(block).originalText)![0]);
  const reasons = (parts: Part[]): string[] => analyzeLegalInsights({ blocks: counted(parts) }).crossRefs.map((one) => one.reason.replace(/;.*/, ''));

  it('finds the number each clause had', () => {
    expect(originals([['1', 'Data'], ['1.1', 'A'], ['2', 'Fees', 'deleted'], ['2.1', 'B', 'deleted'], ['2', 'Term'], ['2.1', 'C'], ['2.2', 'D', 'deleted'], ['2.2', 'E'], ['3', 'Law'], ['3.1', 'F']]))
      .toEqual(['1', '1.1', '2', '2.1', '3', '3.1', '2.2', '3.3', '4', '4.1']);
    // Added, and written anew.
    expect(originals([['1', 'Data'], ['2', 'Fees', 'inserted'], ['3', 'Term'], ['3', 'Law', 'deleted'], ['4', 'Courts', 'inserted'], ['5', 'Notices']])).toEqual(['1', '', '2', '3', '', '4']);
    // Letters, Roman numerals, and "Article 2" over "2.1".
    expect(originals([['1.', 'Pay'], ['(a)', 'one'], ['(b)', 'two', 'deleted'], ['(b)', 'three'], ['(i)', 'four', 'deleted'], ['(i)', 'five'], ['(c)', 'six'], ['2.', 'Term'], ['(a)', 'seven']])).toEqual(['1.', '(a)', '(b)', '(c)', '(i)', '(ii)', '(d)', '2.', '(a)']);
    expect(originals([['ARTICLE I', 'Data'], ['ARTICLE II', 'Loans', 'deleted'], ['ARTICLE II', 'Default'], ['2.1', 'It is.'], ['ARTICLE III', 'Law']])).toEqual(['ARTICLE I', 'ARTICLE II', 'ARTICLE III', '3.1', 'ARTICLE IV']);
    // Only the heading went, or only a heading was put in.
    expect(originals([['1.', 'Data'], ['1.1', 'A'], ['1.2', 'B'], ['2.', 'Fees', 'deleted'], ['2.1', 'C', 'deleted'], ['1.3', 'D'], ['1.4', 'E'], ['2.', 'Term'], ['2.1', 'F']])).toEqual(['1.', '1.1', '1.2', '2.', '2.1', '2.2', '2.3', '3.', '3.1']);
    expect(originals([['1.', 'Data'], ['1.1', 'A'], ['1.2', 'B'], ['2.', 'Fees', 'inserted'], ['2.1', 'C', 'inserted'], ['2.2', 'D'], ['3.', 'Term'], ['3.1', 'E']])).toEqual(['1.', '1.1', '1.2', '', '', '1.3', '2.', '2.1']);
    // A clause that was split in two.
    const halves = counted([['1.', 'Term'], ['1.1', 'It ends in a year.'], ['1.2', 'Either party may end it.'], ['1.3', 'It may be renewed.']]);
    halves[1]!.breakAdded = true;
    expect(withOriginalNumbers(halves).map((block) => projectBlockText(block).originalText.split(' ')[0])).toEqual(['1.', '1.1', 'Either', '1.2']);
    // The number shown on a clause that went can be wrong. Its neighbours tell.
    expect(originals([['7', 'Data'], ['2', 'Fees', 'deleted'], ['8', 'Term']])).toEqual(['7', '8', '9']);
    // A list in a clause begins at 1, and the clauses go on after it. So does a schedule.
    expect(originals([['1', 'Data', 'deleted'], ['1', 'Fees'], ['2', 'Term'], ['1', 'first'], ['2', 'second', 'deleted'], ['2', 'third'], ['3', 'Law'], ['1', 'Hours'], ['2', 'Staff']])).toEqual(['1', '2', '3', '1', '2', '3', '4', '1', '2']);
  });

  it('warns of every reference that now leads to another clause, in the middle of the contract too', () => {
    const contract: Part[] = [['1', 'Data'], ['1.1', 'Subject to clause 3 and clause 4.1.'], ['2', 'Fees', 'deleted'], ['2.1', 'They are due.', 'deleted'], ['2', 'Term'], ['2.1', 'It ends in June.'], ['3', 'Law'], ['3.1', 'English law applies.'], ['4', 'Notices'], ['4.1', 'In writing.']];
    expect(reasons(contract)).toEqual(['Old Clause 3 was renumbered to Clause 2 in this turn (new content now sits at Clause 3)', 'Old Clause 4.1 was renumbered to Clause 3.1 in this turn (new content now sits at Clause 4.1)']);
    // The words of the sub-clause were changed: the clause above it tells.
    expect(reasons([['1', 'See clause 3.1.'], ['2', 'Fees', 'deleted'], ['2', 'Term'], ['2.1', 'New words.', 'inserted'], ['2.2', 'Old words.']])).toEqual(['Old Clause 3.1 was renumbered to Clause 2.2 in this turn']);
    expect(reasons([['1', 'See clause 2.'], ['2', 'Fees'], ['3', 'Term', 'inserted']])).toEqual([]);
  });
});

/** "{old|new}" is a change. */
const marked = (lines: string[]): IntelBlock[] => lines.map((line, index) => ({
  index, kind: 'paragraph', page: 1,
  spans: line.split(/(\{[^}]*\})/).filter(Boolean).flatMap((part, n): IntelBlock['spans'] => {
    if (part[0] !== '{') return [{ op: 'equal', text: part }];
    const [was, now] = part.slice(1, -1).split('|');
    return [...(was ? [{ op: 'delete' as const, text: was, stopId: n + 1 }] : []), ...(now ? [{ op: 'insert' as const, text: now, stopId: n + 1 }] : [])];
  }),
}));
const told = (lines: string[]): string[] => analyzeLegalInsights({ blocks: marked(lines) }).crossRefs.map((one) => one.reason.replace(/;.*/, ''));

describe('a paragraph that is in both versions is the same clause, whatever its number and its words', () => {
  it('follows clauses that begin with the same words', () => {
    const same = 'The Supplier shall ensure that all';
    expect(told(['1. Term', 'x', '2. Services', `2.1 ${same} staff are trained.`, `{2.2 ${same} sites are clean.|}`, `2.{3|2} ${same} data are safe.`, `2.{4|3} ${same} tools are tested.`, '3. General', 'See clause 2.3 and clause 2.4.']))
      .toEqual(['Old Clause 2.3 was renumbered to Clause 2.2 in this turn (new content now sits at Clause 2.3)', 'Old Clause 2.4 was renumbered to Clause 2.3 in this turn']);
    expect(told(['1. Term', 'x', '{2. Premises|}', '{They are on the plan.|}', '{3|2}. Services', `{3|2}.1 ${same} staff are trained.`, `{3.2 ${same} sites are clean.|}`, `{3.3|2.2} ${same} data are safe.`, `{3.4|2.3} ${same} tools are tested.`, '{4|3}. General', 'See clause 3.3 and clause 3.4.']))
      .toEqual(['Old Clause 3.3 was renumbered to Clause 2.2 in this turn', 'Old Clause 3.4 was renumbered to Clause 2.3 in this turn']);
  });

  it('follows the items under a clause, though the clause has no title', () => {
    for (const clause of ['2. The Customer shall do all of the following:', '2. Duties']) {
      expect(told(['1. Term', 'x', clause, '(a) pay;', '{(b) report;|}', '({c|b}) keep records.', '3. General', 'See clause 2(c) and clause 2(b).']), clause)
        .toEqual(['Old Clause 2(c) was renumbered to Clause 2(b) in this turn', 'Old Clause 2(b) was deleted in this turn, and old Clause 2(c) was renumbered to Clause 2(b)']);
    }
  });

  it('knows clauses that changed places by their titles, and never takes a paragraph of a schedule for one', () => {
    expect(told(['1. Term', 'x', '2. {Payment|Liability}', 'a', '3. {Liability|Payment}', 'b', '4. General', 'See clause 2 and clause 3.']))
      .toEqual(['Old Clause 2 was renumbered to Clause 3 in this turn (new content now sits at Clause 2)', 'Old Clause 3 was renumbered to Clause 2 in this turn (new content now sits at Clause 3)']);
    expect(told(['1. Term', 'x', '{2. Payment|}', '{Money.|}', '{3|2}. General', 'See clause 2.', 'Schedule 1 - Fees', '1. Rates', 'x', '2. Taxes', 'x', '3. Payment', 'x'])).toEqual(['Old Clause 2 was deleted in this turn, and old Clause 3 was renumbered to Clause 2']);
  });

  it('goes by the text below, where the name of a part stays in its place and its title does not', () => {
    const pay = 'The Customer pays each invoice within thirty days.';
    const audit = '{The Customer may audit the books once a year.|}';
    expect(told(['1. Term', 'See Schedule 2 on prices and Schedule 3 on service levels.', 'Schedule 1', 'Services', 'The site is hosted.', 'Schedule 2', '{Prices|}', '{The price is fixed for a year.|}', '{Schedule 3|}', 'Service levels', 'The levels are these.']))
      .toEqual(['Old Schedule 2 was deleted in this turn, and old Schedule 3 was renumbered to Schedule 2', 'Old Schedule 3 was renumbered to Schedule 2 in this turn']);
    expect(told(['Section 1. Term', 'x', 'Section 2. {Audit|}', audit, '{Section 3.|} Payment', pay, 'Section {4|3}. General', 'Money is due under Section 3; the audit right is in Section 2.']))
      .toEqual(['Old Section 3 was renumbered to Section 2 in this turn (new content now sits at Section 3)', 'Old Section 2 was deleted in this turn, and old Section 3 was renumbered to Section 2']);
    // A new title over the old text.
    expect(told(['1. Term', 'x', '{2. Audit|}', audit, '{3. Payment|2. Charges}', pay, '{4|3}. General', 'Late payment is a breach of clause 3.'])).toEqual(['Old Clause 3 was renumbered to Clause 2 in this turn (new content now sits at Clause 3)']);
    // The title went, and the text joined the clause before it.
    expect(told(['1. Term', 'It is a year.', '{2. Payment|}', pay, '{3|2}. General', 'Late payment is a breach of clause 2.'])).toEqual(['The text of old Clause 2 now stands in Clause 1']);
    // Redrafted where it stands: the same clause.
    expect(told(['1. Term', 'x', '2. {Payment|Charges}', 'The Customer pays each {invoice within thirty|bill in ten} days.', '3. General', 'Late payment is a breach of clause 2.'])).toEqual([]);
  });

  it('leaves a schedule alone that is only a name', () => {
    expect(told(['1. Term', 'See Schedule 2 and Schedule 3; {30|45} days.', 'Schedule 2', 'Schedule 3', 'Schedule 4', 'Forms'])).toEqual([]);
  });

  it('says so if another clause or item was put in the place of the one it names', () => {
    expect(told(['1. Term', 'x', '{2. Audit|}', '{The Customer may audit the books.|}', '{|2. Insurance}', '{|The Supplier keeps insurance.}', '3. General', 'The audit right in clause 2 survives.'])).toEqual(['Old Clause 2 was deleted in this turn, and a new Clause 2 stands in its place']);
    expect(told(['1. Duties', '(a) pay;', '{(b) send a report;|(b) keep insurance;}', '(c) keep records.', '2. General', 'The report under clause 1(b) is monthly.'])).toEqual(['Old Clause 1(b) was deleted in this turn, and a new Clause 1(b) stands in its place']);
  });

  it('is not put at ease by the same number in a schedule or a list', () => {
    expect(told(['1. Term', 'x', '2. Payment', '2.1 The fee is due.', '{2.2 The Customer may set off.|}', '3. General', 'Set-off under clause 2.2 is limited.', 'Schedule 1 - Services', '2. Support', '2.1 By phone.', '2.2 By mail.'])).toEqual(['Clause 2.2 was deleted in this turn.']);
    expect(told(['1. Term', 'x', '2. General', 'See clause 3 on audit. The Supplier shall:', '1. host;', '2. support; and', '3. train.', '{3. Audit|}', '{The Customer may audit the books.|}'])).toEqual(['Clause 3 was deleted in this turn.']);
  });

  it('reads a reference at the start of a paragraph, "14.2c", and "of the Agreement"', () => {
    const moved = (line: string): string[] => told(['1. Term', 'x', '{2. Fees|}', '{3|2}. Pay', '{3|2}.1 The Customer pays:', '(a) in cash; or', '(b) by card.', '{3|2}.2 Interest is due.', line]);
    const to = (was: string, now: string): string => `Old Clause ${was} was renumbered to Clause ${now} in this turn`;
    expect(moved('Clauses 3.1 and 3.2 shall survive.')).toEqual([to('3.1', '2.1'), to('3.2', '2.2')]);
    expect(moved('Clause 3.2 survives.')).toEqual([to('3.2', '2.2')]);
    expect(moved('It is paid under clause 3.1b.')).toEqual([to('3.1(b)', '2.1(b)')]);
    expect(moved('It is due under clause 3.2 of the Agreement.')).toEqual([to('3.2', '2.2')]);
    expect(moved('It is due under clause 3.2 of the Lease, and clause 3.1 of the Agreement dated 1 May 2020.')).toEqual([]);
  });

  it('counts a reference as new if only a part of its number was taken out', () => {
    expect(told(['1. Term', 'x', '2. Pay', 'See clause {1|}9 and clause 7{.1|}.', '3. End', 'x'])).toEqual(['No Clause 9 was found in the modified document.', 'No Clause 7 was found in the modified document.']);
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

  it('goes on with the next clause after a list inside a clause, whatever the list looks like', () => {
    const para = (n: number): Row => ({ was: `${n}. The Buyer shall pay the sum of $${n}00 to the Seller on the day named.`, now: `${n}. The Buyer shall pay the sum of $${n}50 to the Seller on the day named.` });
    expect(labels([para(1), '2. The Buyer shall:', '1. pay the invoice;', '2. keep records; and', '3. report.', para(3), para(4)])).toEqual(['Section 1', 'Section 3', 'Section 4']);
    const list = ['Hosting', 'Support', 'Training', 'Repair', 'Removal'].flatMap((name, i) => [`${i + 1}. ${name}`, 'It is supplied on demand.']);
    expect(labels(['1. Definitions', 'Words.', '2. Services', 'Words.', ...list, '3. Fees', fee(3), '4. Term', fee(4)])).toEqual(['Section 3 — Fees', 'Section 4 — Term']);
    expect(labels(['1. Definitions', 'Words.', '2. Services', 'Words.', '1. Hosting', '2. Support', '3. Fees', fee(3), '4. Term', fee(4)])).toEqual(['Section 3 — Fees', 'Section 4 — Term']);
  });

  it('is not misled by the contents, by parties numbered like clauses, or by an address', () => {
    expect(labels(['1. Definitions', '2. Payment', 'Schedule 1 – Services', '1. Definitions', fee(1), '2. Payment', fee(2)])).toEqual(['Section 1 — Definitions', 'Section 2 — Payment']);
    expect(labels(['CONTENTS', '1. Definitions', '2. Payment', '2.1 Interest', '3. Term', 'AGREEMENT', fee(9), '1. Definitions', fee(1), '2. Payment', fee(2)])).toEqual(['Preamble', 'Section 1 — Definitions', 'Section 2 — Payment']);
    expect(labels(['1. ACME LIMITED, a company registered in England; and', '2. BETA LIMITED, a company registered in Wales.', '1. Definitions', fee(1), '2. Payment', fee(2), '3. Term', fee(3)])).toEqual(['Section 1 — Definitions', 'Section 2 — Payment', 'Section 3 — Term']);
    expect(labels(['12 High Street, London', 'Dear Sir', fee(1)])).toEqual(['Preamble']);
    expect(labels(['1 Definitions', fee(1), '2 Payment', fee(2)])).toEqual(['Section 1 — Definitions', 'Section 2 — Payment']);
  });

  it('names a paragraph of a schedule as that, not as a clause of the contract', () => {
    expect(labels(['1. Definitions', fee(1), '2. Payment', fee(2), 'Schedule 1 – Services', '1. Hosting', fee(3), '2. Support', '2.1 Hours', fee(4), 'SCHEDULE 2', fee(5)])).toEqual([
      'Section 1 — Definitions', 'Section 2 — Payment', 'Schedule 1, paragraph 1 — Hosting', 'Schedule 1, paragraph 2.1', 'SCHEDULE 2',
    ]);
  });

  it('still reports a broken reference beside a law, an order form or the word "may"', () => {
    const start = ['1. Data', 'Words.', '2. Term', 'Words.', '3. Law', 'Words.'];
    for (const [text, missing] of [
      ['clauses 3 and 9 may be varied', 'Clause 9'], ['clause 12 and Companies Act 2006', 'Clause 12'], ['clause 12 and Order Form 1', 'Clause 12'], ['Schedule 4 and Regulations made under it', 'Schedule 4'],
      ['clause 9 and Code of Conduct', 'Clause 9'], ['clause 12 (Data Protection) and Data Protection Regulations', 'Clause 12'], ['clause 12, GDPR and other laws', 'Clause 12'], ['clause 12 (Data Protection), GDPR and law', 'Clause 12'],
      ['Section 9 of this Agreement and the Data Protection Act', 'Section 9'],
    ]) expect(found([...start, `This is subject to ${text}.`]), text).toEqual([`No ${missing} was found in the modified document.`]);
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

  it('keeps what this revision broke apart from what could not be found before it either', () => {
    const report = analyzeLegalInsights({ blocks: blocks([
      '1. Data', 'Words.', '2. Term', 'See section 45, clause 3 and clause 9.', { was: '3. Notices', now: '' }, { was: 'It ends on notice.', now: 'It ends under clause 8.' },
    ]) });
    expect(report.crossRefs.map((one) => one.reason)).toEqual(['Clause 3 was deleted in this turn.', 'No Clause 8 was found in the modified document.']);
    expect(report.unfoundBefore.map((one) => one.referenceText)).toEqual(['Section 45', 'Clause 9']);
    expect(report.counts).toMatchObject({ crossRefs: 2, crossRefErrors: 2 });
    expect(formatFullInsightsPlainText(report)).toContain('2 references could not be checked and are not listed here: no such clause or schedule was found in either version. They may name a law or another document.');
  });

  // Each of these is from a contract that a public body published (tests/corpus).
  it('reads the wording of real contracts', () => {
    const start = ['1. Data', 'Words.', '2. Term', '2.1 Words.'];
    for (const text of [
      'NOTE FUNDAMENTAL CLAUSES HIGHLIGHTED BLUE', 'USE THE FOLLOWING CLAUSES FOR VOLUNTARY AIDED SCHOOLS', '[Delete Appendix If Not Applicable]', 'as entered in Schedule Part 3A before the award', 'set out in Prescribed Clause LR13 in the register',
      'a notice under section 146 or section 147 of the Law of Property Act 1925', 'the restrictions in Schedule 4A to the Land Registration Act', 'the Drug Act (21 U.S.C. Section 301 et seq.)', 'within the meaning of Code Section 897(c)-2', 'under section 25 of the National Health Service Act 2006',
      'a declaration complying with Schedule 2 to that Order', 'Delete clause 2.1e below',
    ]) expect(found([...start, text]), text).toEqual([]);
  });

  it('reads a contract in two languages, side by side in a table', () => {
    const rows: Row[] = ['Artikel 7 Übertragung | Article 7 Transfer of Shares', 'Die Aktien. | The shares.', 'Artikel 8 Einberufung | Article 8 Convocation', { was: 'Binnen 20 Tagen. | Within 20 days, subject to Article 7.', now: 'Binnen 21 Tagen. | Within 21 days, subject to Article 7.' }];
    const kinds = Object.fromEntries(rows.map((_, i) => [i, 'table_row' as const]));
    expect(found(rows, 'table_row')).toEqual([]);
    expect(labels(rows, kinds)).toEqual(['Article 8 — Convocation']);
  });

  it('does not take the contents, or a list of the schedules, for the schedules', () => {
    expect(labels(['CONTENTS', 'Schedule 1 – Services', 'Schedule 2 – Fees', 'Schedule 3 – Staff', 'AGREEMENT', fee(9), '1. Definitions', fee(1), '[Schedule 1 – Services', fee(2)])).toEqual(['Preamble', 'Section 1 — Definitions', 'Schedule 1 — Services']);
    expect(labels(['Schedule 1 – Services', 'A. Hours', 'Schedule 7 – Staff', 'Particulars', fee(9), 'SCHEDULE 1', fee(1)])).toEqual(['Preamble', 'SCHEDULE 1']);
    expect(labels(['Schedule 2 16', '1. Definitions', fee(1)], { 0: 'contents' })).toEqual(['Section 1 — Definitions']);
  });

  it('gives no page where none is known', () => {
    const report = analyzeLegalInsights({ blocks: blocks(['1. Payment', fee(1)]) });
    report.figures[0]!.page = 0;
    expect(formatFiguresDigestPlainText(report)).toContain('Section 1 — Payment: $100 → $150');
  });
});
