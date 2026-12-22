import { describe, expect, it } from 'vitest';
import { annotateClauseLabels } from '../../src/producer/legal-intel/context';
import { extractDefinedTermRipples } from '../../src/producer/legal-intel/defined-terms';
import type { IntelBlock, IntelSpan } from '../../src/producer/legal-intel/types';

function makeBlock(index: number, page: number, spans: IntelSpan[], kind: IntelBlock['kind'] = 'paragraph'): IntelBlock {
  return { index, kind, page, spans };
}

function runTerms(blocks: IntelBlock[]) {
  return extractDefinedTermRipples(annotateClauseLabels(blocks));
}

describe('extractDefinedTermRipples (PR 1B)', () => {
  it('flags edited dedicated definition and finds whole-word and plural ripple usages outside the definition', () => {
    const ripples = runTerms([
      makeBlock(0, 1, [{ op: 'equal', text: 'Section 1.1 Definitions' }], 'heading'),
      makeBlock(1, 1, [
        { op: 'equal', text: '"Material Adverse Effect" means any event that' },
        { op: 'delete', text: 'materially', stopId: 1 },
        { op: 'insert', text: 'reasonably could be expected to', stopId: 2 },
        { op: 'equal', text: 'impair the Business.' },
      ]),
      makeBlock(2, 1, [
        { op: 'equal', text: '"Business Day" shall mean any day other than a Saturday or Sunday.' },
      ]),
      makeBlock(3, 5, [{ op: 'equal', text: 'Section 4.1 Closing Conditions' }], 'heading'),
      makeBlock(4, 5, [{ op: 'equal', text: 'No Material Adverse Effect shall have occurred since the date hereof.' }]),
      makeBlock(5, 9, [{ op: 'equal', text: 'Section 7.2 Representations' }], 'heading'),
      makeBlock(6, 9, [{ op: 'equal', text: 'There have been no Material Adverse Effects disclosed in Schedule A.' }]),
    ]);

    expect(ripples).toHaveLength(1);
    const mae = ripples[0]!;
    expect(mae.term).toBe('Material Adverse Effect');
    expect(mae.status).toBe('modified');
    expect(mae.definitionPage).toBe(1);
    expect(mae.definitionClauseLabel).toContain('Section 1.1');
    expect(mae.usageCount).toBe(2);
    expect(mae.usages.map((u) => [u.page, u.clauseLabel, u.occurrenceCount])).toEqual([
      [5, 'Section 4.1 — Closing Conditions', 1],
      [9, 'Section 7.2 — Representations', 1],
    ]);
    expect(mae.definitionJump.stopId).toBe(1);
    expect(mae.usages[0]!.jump).toMatchObject({ blockIndex: 4, page: 5, highlightText: 'Material Adverse Effect' });
  });

  it('supports inline parenthetical definitions, French guillemets, and multiple definitions in one block', () => {
    const ripples = runTerms([
      makeBlock(0, 1, [
        { op: 'equal', text: 'This Agreement between Acme Inc. (the "' },
        { op: 'delete', text: 'Buyer', stopId: 1 },
        { op: 'insert', text: 'Purchaser', stopId: 2 },
        { op: 'equal', text: '") and Beta Corp. (each, a "Party") and « Jour ouvrable » désigne ' },
        { op: 'insert', text: 'un jour férié exclu', stopId: 3 },
        { op: 'equal', text: '.' },
      ]),
      makeBlock(1, 2, [{ op: 'equal', text: 'Section 2.1 Covenants' }], 'heading'),
      makeBlock(2, 2, [{ op: 'equal', text: 'The Purchaser shall deliver notice within 5 Jour ouvrable.' }]),
      makeBlock(3, 3, [{ op: 'equal', text: 'The Buyer previously agreed to pay.' }]),
    ]);

    const byTerm = new Map(ripples.map((r) => [r.term, r]));
    expect(byTerm.get('Buyer')?.status).toBe('deleted');
    expect(byTerm.get('Buyer')?.usageCount).toBe(1);
    expect(byTerm.get('Purchaser')?.status).toBe('added');
    expect(byTerm.get('Purchaser')?.usageCount).toBe(1);
    expect(byTerm.get('Jour ouvrable')?.status).toBe('modified');
    expect(byTerm.get('Jour ouvrable')?.usageCount).toBe(1);
    // Unchanged "Party" must NOT appear
    expect(byTerm.has('Party')).toBe(false);
  });

  it('handles added and deleted definitions cleanly and sorts by highest ripple usage count first', () => {
    const ripples = runTerms([
      makeBlock(0, 1, [{ op: 'equal', text: 'Section 1.1 Definitions' }], 'heading'),
      makeBlock(1, 1, [{ op: 'insert', text: '"Closing Date" means March 31, 2027.', stopId: 1 }]),
      makeBlock(2, 1, [{ op: 'delete', text: '"Legacy Cap" means $100,000.', stopId: 2 }]),
      makeBlock(3, 2, [{ op: 'equal', text: 'Section 2.1 Delivery' }], 'heading'),
      makeBlock(4, 2, [{ op: 'equal', text: 'On the Closing Date, shares transfer.' }]),
      makeBlock(5, 3, [{ op: 'equal', text: 'Section 3.1 Indemnity' }], 'heading'),
      makeBlock(6, 3, [{ op: 'equal', text: 'Subject to the Legacy Cap.' }]),
      makeBlock(7, 4, [{ op: 'equal', text: 'Section 4.1 Survival' }], 'heading'),
      makeBlock(8, 4, [{ op: 'equal', text: 'The Legacy Cap survives closing.' }]),
    ]);

    expect(ripples.map((r) => [r.term, r.status, r.usageCount])).toEqual([
      ['Legacy Cap', 'deleted', 2],
      ['Closing Date', 'added', 1],
    ]);
  });

  it('enforces anti-noise rules: ignores single letters, lowercase quotes, unquoted capitalized nouns, and substring hits', () => {
    const ripples = runTerms([
      makeBlock(0, 1, [{ op: 'equal', text: 'Section 1.1 Definitions' }], 'heading'),
      makeBlock(1, 1, [
        { op: 'equal', text: '"Cap" means ' },
        { op: 'delete', text: '$100,000', stopId: 1 },
        { op: 'insert', text: '$200,000', stopId: 2 },
        { op: 'equal', text: '. Also "A" means letter one and "as is" means ' },
        { op: 'insert', text: 'without warranty', stopId: 3 },
        { op: 'equal', text: '. The Agreement and Court ' },
        { op: 'insert', text: 'shall govern', stopId: 4 },
        { op: 'equal', text: '.' },
      ]),
      makeBlock(2, 2, [{ op: 'equal', text: 'Capital and Capacity exceed the Agreement threshold before the Court.' }]),
      makeBlock(3, 3, [{ op: 'equal', text: 'The Cap applies strictly to direct claims.' }]),
    ]);

    expect(ripples).toHaveLength(1);
    expect(ripples[0]!.term).toBe('Cap');
    expect(ripples[0]!.usageCount).toBe(1);
    expect(ripples[0]!.usages[0]!.page).toBe(3);
  });

  it('does not count the definition block itself as a ripple usage even when term repeats inside it', () => {
    const ripples = runTerms([
      makeBlock(0, 1, [
        { op: 'equal', text: '"Indemnified Party" has the meaning set forth in Section 8.1; each Indemnified Party ' },
        { op: 'insert', text: 'must notify promptly.', stopId: 1 },
      ]),
    ]);
    expect(ripples).toHaveLength(1);
    expect(ripples[0]!.usageCount).toBe(0);
    expect(ripples[0]!.usages).toEqual([]);
  });

  it('handles simple plurals safely (Party -> Parties) and curly quotes', () => {
    const ripples = runTerms([
      makeBlock(0, 1, [
        { op: 'equal', text: '“Party” means ' },
        { op: 'delete', text: 'Buyer', stopId: 1 },
        { op: 'insert', text: 'Buyer or Seller', stopId: 2 },
        { op: 'equal', text: '.' },
      ]),
      makeBlock(1, 2, [{ op: 'equal', text: 'The Parties shall cooperate in good faith.' }]),
    ]);
    expect(ripples).toHaveLength(1);
    expect(ripples[0]!.usageCount).toBe(1);
    expect(ripples[0]!.usages[0]!.occurrenceCount).toBe(1);
  });
});
