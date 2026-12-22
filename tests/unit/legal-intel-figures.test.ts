import { describe, expect, it } from 'vitest';
import { annotateClauseLabels } from '../../src/producer/legal-intel/context';
import { extractFigureChanges } from '../../src/producer/legal-intel/figures-digest';
import type { IntelBlock, IntelSpan } from '../../src/producer/legal-intel/types';

function makeBlock(spans: IntelSpan[], opts: Partial<IntelBlock> = {}): IntelBlock {
  return {
    index: opts.index ?? 0,
    kind: opts.kind ?? 'paragraph',
    page: opts.page ?? 1,
    spans,
    clauseLabel: opts.clauseLabel,
  };
}

function runFigures(blocks: IntelBlock[]) {
  return extractFigureChanges(annotateClauseLabels(blocks));
}

describe('extractFigureChanges (PR 1A)', () => {
  describe('currency & monetary amounts', () => {
    it('detects dollar replacement including split-token where "$" is equal', () => {
      const hits = runFigures([
        makeBlock([{ op: 'equal', text: 'Section 8.1 Limitation of Liability' }], { kind: 'heading', index: 0, page: 12 }),
        makeBlock(
          [
            { op: 'equal', text: 'Liability shall not exceed $' },
            { op: 'delete', text: '5,000,000', stopId: 1 },
            { op: 'insert', text: '7,500,000', stopId: 2 },
            { op: 'equal', text: 'in aggregate.' },
          ],
          { index: 1, page: 12 },
        ),
      ]);
      expect(hits).toHaveLength(1);
      expect(hits[0]).toMatchObject({
        category: 'currency',
        changeKind: 'modified',
        before: '$5,000,000',
        after: '$7,500,000',
        page: 12,
        clauseLabel: 'Section 8.1 — Limitation of Liability',
      });
      expect(hits[0]!.jump.stopId).toBeDefined();
      expect(hits[0]!.contextSnippet).toContain('$7,500,000');
    });

    it('detects USD/CAD, GBP, EUR, and shorthand M/k amounts', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Basket is ' },
          { op: 'delete', text: 'USD 2.5 million', stopId: 1 },
          { op: 'insert', text: 'USD 3.0 million', stopId: 2 },
          { op: 'equal', text: ' and cap is ' },
          { op: 'delete', text: 'CAD 500k', stopId: 3 },
          { op: 'insert', text: 'CAD 750k', stopId: 4 },
          { op: 'equal', text: ', deposit ' },
          { op: 'delete', text: '£100,000', stopId: 5 },
          { op: 'insert', text: '£150,000', stopId: 6 },
          { op: 'equal', text: ', fee ' },
          { op: 'delete', text: '€1.2M', stopId: 7 },
          { op: 'insert', text: '€1.5M', stopId: 8 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
        ['currency', 'USD 2.5 million', 'USD 3.0 million'],
        ['currency', 'CAD 500k', 'CAD 750k'],
        ['currency', '£100,000', '£150,000'],
        ['currency', '€1.2M', '€1.5M'],
      ]);
    });

    it('detects French/Canadian spaced amounts with trailing "$"', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Le montant est de ' },
          { op: 'delete', text: '1 000 $', stopId: 1 },
          { op: 'insert', text: '2 500 $', stopId: 2 },
          { op: 'equal', text: ' ou ' },
          { op: 'delete', text: '5 000 000 $', stopId: 3 },
          { op: 'insert', text: '6 000 000 $', stopId: 4 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
        ['currency', '1 000 $', '2 500 $'],
        ['currency', '5 000 000 $', '6 000 000 $'],
      ]);
    });

    it('does not double-match written-out amount paired with parenthetical figure', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Cap of ' },
          { op: 'delete', text: 'five million dollars ($5,000,000)', stopId: 1 },
          { op: 'insert', text: 'ten million dollars ($10,000,000)', stopId: 2 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits).toHaveLength(1);
      expect(hits[0]).toMatchObject({
        category: 'currency',
        before: 'five million dollars ($5,000,000)',
        after: 'ten million dollars ($10,000,000)',
      });
    });
  });

  describe('percentages & basis points', () => {
    it('detects %, per cent, French %, bps, and basis points', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Interest ' },
          { op: 'delete', text: '15%', stopId: 1 },
          { op: 'insert', text: '20%', stopId: 2 },
          { op: 'equal', text: '; fee ' },
          { op: 'delete', text: '2.5 per cent', stopId: 3 },
          { op: 'insert', text: '3.0 per cent', stopId: 4 },
          { op: 'equal', text: '; taux ' },
          { op: 'delete', text: '2,5 %', stopId: 5 },
          { op: 'insert', text: '3,5 %', stopId: 6 },
          { op: 'equal', text: '; margin ' },
          { op: 'delete', text: '250 bps', stopId: 7 },
          { op: 'insert', text: '300 bps', stopId: 8 },
          { op: 'equal', text: '; step ' },
          { op: 'delete', text: '50 basis points', stopId: 9 },
          { op: 'insert', text: '75 basis points', stopId: 10 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
        ['percentage', '15%', '20%'],
        ['percentage', '2.5 per cent', '3.0 per cent'],
        ['percentage', '2,5 %', '3,5 %'],
        ['percentage', '250 bps', '300 bps'],
        ['percentage', '50 basis points', '75 basis points'],
      ]);
    });
  });

  describe('time periods & deadlines', () => {
    it('detects split-token days, Business Days, paired word/numeral months, years, hours, hyphenated, and French', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Pay within ' },
          { op: 'delete', text: '30', stopId: 1 },
          { op: 'insert', text: '60', stopId: 2 },
          { op: 'equal', text: ' days; notice of ' },
          { op: 'delete', text: '10 Business Days', stopId: 3 },
          { op: 'insert', text: '5 Business Days', stopId: 4 },
          { op: 'equal', text: '; survival ' },
          { op: 'delete', text: 'six (6) months', stopId: 5 },
          { op: 'insert', text: 'twelve (12) months', stopId: 6 },
          { op: 'equal', text: '; term ' },
          { op: 'delete', text: '3 years', stopId: 7 },
          { op: 'insert', text: '5 years', stopId: 8 },
          { op: 'equal', text: '; cure within ' },
          { op: 'delete', text: '48 hours', stopId: 9 },
          { op: 'insert', text: '24 hours', stopId: 10 },
          { op: 'equal', text: '; a ' },
          { op: 'delete', text: '30-day', stopId: 11 },
          { op: 'insert', text: '60-day', stopId: 12 },
          { op: 'equal', text: ' window; délai de ' },
          { op: 'delete', text: '30 jours', stopId: 13 },
          { op: 'insert', text: '45 jours', stopId: 14 },
          { op: 'equal', text: ' ou ' },
          { op: 'delete', text: '10 jours ouvrables', stopId: 15 },
          { op: 'insert', text: '15 jours ouvrables', stopId: 16 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
        ['duration', '30 days', '60 days'],
        ['duration', '10 Business Days', '5 Business Days'],
        ['duration', 'six (6) months', 'twelve (12) months'],
        ['duration', '3 years', '5 years'],
        ['duration', '48 hours', '24 hours'],
        ['duration', '30-day', '60-day'],
        ['duration', '30 jours', '45 jours'],
        ['duration', '10 jours ouvrables', '15 jours ouvrables'],
      ]);
    });
  });

  describe('calendar dates', () => {
    it('detects English, split-token, numeric, ISO, and French dates', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Long-stop date: ' },
          { op: 'delete', text: 'December', stopId: 1 },
          { op: 'insert', text: 'March', stopId: 2 },
          { op: 'equal', text: ' 31, ' },
          { op: 'delete', text: '2026', stopId: 3 },
          { op: 'insert', text: '2027', stopId: 4 },
          { op: 'equal', text: '; alt ' },
          { op: 'delete', text: '31/12/2026', stopId: 5 },
          { op: 'insert', text: '30/06/2027', stopId: 6 },
          { op: 'equal', text: '; ISO ' },
          { op: 'delete', text: '2026-12-31', stopId: 7 },
          { op: 'insert', text: '2027-03-31', stopId: 8 },
          { op: 'equal', text: '; FR ' },
          { op: 'delete', text: '31 décembre 2026', stopId: 9 },
          { op: 'insert', text: '30 juin 2027', stopId: 10 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
        ['date', 'December 31, 2026', 'March 31, 2027'],
        ['date', '31/12/2026', '30/06/2027'],
        ['date', '2026-12-31', '2027-03-31'],
        ['date', '31 décembre 2026', '30 juin 2027'],
      ]);
    });
  });

  describe('thresholds, multipliers & ratios', () => {
    it('detects covenant multipliers and ratios', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Leverage ' },
          { op: 'delete', text: '3.5x', stopId: 1 },
          { op: 'insert', text: '4.0x', stopId: 2 },
          { op: 'equal', text: ', coverage ' },
          { op: 'delete', text: '1.25:1', stopId: 3 },
          { op: 'insert', text: '1.50:1', stopId: 4 },
          { op: 'equal', text: ', ratio ' },
          { op: 'delete', text: '3.00 to 1.00', stopId: 5 },
          { op: 'insert', text: '3.50 to 1.00', stopId: 6 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits.map((h) => [h.category, h.before, h.after])).toEqual([
        ['threshold', '3.5x', '4.0x'],
        ['threshold', '1.25:1', '1.50:1'],
        ['threshold', '3.00 to 1.00', '3.50 to 1.00'],
      ]);
    });
  });

  describe('added-only & removed-only figures', () => {
    it('surfaces newly inserted and deleted figures cleanly', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Customer pays a fee of ' },
          { op: 'insert', text: '$250,000', stopId: 1 },
          { op: 'equal', text: ' on closing.' },
        ]),
        makeBlock(
          [
            { op: 'equal', text: 'Notice period of ' },
            { op: 'delete', text: '90 days', stopId: 2 },
            { op: 'equal', text: ' applies.' },
          ],
          { index: 1, page: 3 },
        ),
      ]);
      expect(hits).toHaveLength(2);
      expect(hits[0]).toMatchObject({ changeKind: 'added', before: null, after: '$250,000', category: 'currency' });
      expect(hits[1]).toMatchObject({ changeKind: 'removed', before: '90 days', after: null, category: 'duration', page: 3 });
    });
  });

  describe('anti-noise safeguards', () => {
    it('ignores bare clause numbers, page numbers, and untouched figures near unrelated edits', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'See Section ' },
          { op: 'delete', text: '4.2', stopId: 1 },
          { op: 'insert', text: '4.3', stopId: 2 },
          { op: 'equal', text: ' and Page ' },
          { op: 'delete', text: '3', stopId: 3 },
          { op: 'insert', text: '4', stopId: 4 },
          { op: 'equal', text: ' of 12.' },
        ]),
        makeBlock(
          [
            { op: 'equal', text: 'The Supplier shall ' },
            { op: 'delete', text: 'promptly', stopId: 5 },
            { op: 'insert', text: 'immediately', stopId: 6 },
            { op: 'equal', text: ' pay $300,000.' },
          ],
          { index: 1 },
        ),
      ]);
      expect(hits).toEqual([]);
    });

    it('ignores whitespace-only changes with identical normalized values', () => {
      const hits = runFigures([
        makeBlock([
          { op: 'equal', text: 'Cap is ' },
          { op: 'delete', text: '$1,000,000', stopId: 1 },
          { op: 'insert', text: '$1,000,000\u00A0', stopId: 2 },
          { op: 'equal', text: '.' },
        ]),
      ]);
      expect(hits).toEqual([]);
    });
  });
});
