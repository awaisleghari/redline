import { describe, expect, it } from 'vitest';
import { annotateClauseLabels } from '../../src/producer/legal-intel/context';
import { auditCrossReferences } from '../../src/producer/legal-intel/cross-refs';
import type { IntelBlock, IntelSpan, WordFieldRef } from '../../src/producer/legal-intel/types';

function makeBlock(index: number, page: number, spans: IntelSpan[], kind: IntelBlock['kind'] = 'paragraph'): IntelBlock {
  return { index, kind, page, spans };
}

function runAudit(blocks: IntelBlock[], wordFieldRefs?: WordFieldRef[]) {
  return auditCrossReferences(annotateClauseLabels(blocks), wordFieldRefs);
}

describe('auditCrossReferences (PR 1C)', () => {
  it('flags broken references to deleted sections, missing schedules, compound lists, Roman numerals, and French labels', () => {
    const issues = runAudit([
      makeBlock(0, 1, [{ op: 'equal', text: 'ARTICLE IV — PAYMENT TERMS' }], 'heading'),
      makeBlock(1, 1, [{ op: 'equal', text: 'Section 4.1 Invoices are due net 30.' }]),
      makeBlock(2, 2, [{ op: 'delete', text: 'Section 7.3 Confidentiality obligations survive.', stopId: 1 }], 'heading'),
      makeBlock(3, 3, [{ op: 'equal', text: 'Schedule A — Pricing' }], 'heading'),
      makeBlock(4, 3, [{ op: 'delete', text: 'Schedule B — Transition Services', stopId: 2 }], 'heading'),
      makeBlock(5, 4, [{ op: 'equal', text: 'Section 9.1 Miscellaneous' }], 'heading'),
      makeBlock(6, 4, [
        {
          op: 'equal',
          text: 'Except as provided in Section 7.3, Sections 4.1 and 4.2, Clause 12(b), Exhibit 2.1, Schedule B, and annexe Z, see Article 4 and Schedule A.',
        },
      ]),
    ]);

    const errors = issues.filter((i) => i.reasonKind === 'broken');
    const keys = errors.map((e) => e.targetKey);
    expect(errors.every((e) => e.severity === 'error')).toBe(true);
    expect(keys).toContain('section:7.3');
    expect(keys).toContain('section:4.2');
    expect(keys).toContain('clause:12(b)');
    expect(keys).toContain('exhibit:2.1');
    expect(keys).toContain('schedule:b');
    expect(keys).toContain('annex:z');
    // Valid targets (Article 4 matches ARTICLE IV; Section 4.1 and Schedule A survive)
    expect(keys).not.toContain('section:4.1');
    expect(keys).not.toContain('article:4');
    expect(keys).not.toContain('schedule:a');

    const deletedRef = errors.find((e) => e.targetKey === 'section:7.3')!;
    expect(deletedRef.reason.toLowerCase()).toContain('deleted');
  });

  it('flags silently shifted / renumbered targets (amber warning) when old clause is deleted and next renumbers into its slot', () => {
    const issues = runAudit([
      makeBlock(0, 1, [
        { op: 'equal', text: 'Section 7.2 General Obligations.' },
      ]),
      makeBlock(1, 2, [
        { op: 'delete', text: 'Section 7.3 Confidentiality. Keep secrets safe.', stopId: 1, isOldNumber: false },
      ]),
      makeBlock(2, 2, [
        { op: 'delete', text: 'Section 7.4 ', stopId: 2, isOldNumber: true },
        { op: 'insert', text: 'Section 7.3 ', stopId: 3 },
        { op: 'equal', text: 'Indemnification. Seller shall indemnify Buyer.' },
      ]),
      makeBlock(3, 4, [
        { op: 'equal', text: 'Section 10.1 Survival.' },
      ]),
      makeBlock(4, 4, [
        { op: 'equal', text: 'The obligations are subject to Section 7.3.' },
      ]),
    ]);

    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({
      targetKey: 'section:7.3',
      severity: 'warning',
      reasonKind: 'shifted',
      page: 4,
    });
    expect(issues[0]!.reason.toLowerCase()).toContain('renumber');
  });

  it('flags insertion shifts when a new section pushes an existing section down, while skipping already-updated references', () => {
    const issues = runAudit([
      makeBlock(0, 1, [
        { op: 'insert', text: 'Section 3.2 Compliance. Comply with all laws.', stopId: 1 },
      ]),
      makeBlock(1, 1, [
        { op: 'delete', text: 'Section 3.2 ', stopId: 2, isOldNumber: true },
        { op: 'insert', text: 'Section 3.3 ', stopId: 3 },
        { op: 'equal', text: 'Data Security. Encrypt all customer data.' },
      ]),
      makeBlock(2, 2, [
        { op: 'equal', text: 'Notice applies as defined in Section 3.2.' },
      ]),
      makeBlock(3, 3, [
        { op: 'equal', text: 'Security standards follow Section ' },
        { op: 'delete', text: '3.2', stopId: 4 },
        { op: 'insert', text: '3.3', stopId: 5 },
        { op: 'equal', text: ' of this Agreement.' },
      ]),
    ]);

    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({
      targetKey: 'section:3.2',
      severity: 'warning',
      reasonKind: 'shifted',
      page: 2,
    });
  });

  it('excludes external statutory and third-party agreement references while keeping "of this Agreement" and "hereof"', () => {
    const issues = runAudit([
      makeBlock(0, 1, [{ op: 'equal', text: 'Section 1.1 Tax Compliance' }], 'heading'),
      makeBlock(1, 1, [
        {
          op: 'equal',
          text:
            'Comply with Section 409A of the Internal Revenue Code, Section 12 of the Securities Act, Article 5 of the Credit Agreement, Section 10(b) of the Exchange Act, and article 1457 du Code civil. Also see Section 8.8 of this Agreement and Section 8.9 hereof.',
        },
      ]),
    ]);

    expect(issues.map((i) => i.targetKey)).toEqual(['section:8.8', 'section:8.9']);
  });

  it('ignores TOC dot-leader lines and mid-sentence references when building the target inventory', () => {
    const issues = runAudit([
      makeBlock(0, 1, [{ op: 'equal', text: 'Table of Contents' }], 'heading'),
      makeBlock(1, 1, [{ op: 'equal', text: 'Schedule B .......... 15' }]),
      makeBlock(2, 2, [{ op: 'equal', text: 'Section 2.1 Overview' }], 'heading'),
      makeBlock(3, 2, [{ op: 'equal', text: 'Details are set forth in Schedule B.' }]),
    ]);

    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({
      targetKey: 'schedule:b',
      severity: 'error',
      reasonKind: 'broken',
      page: 2,
    });
  });

  it('validates inline sub-clauses like Section 7.3(a) when Section 7.3 exists and contains (a)', () => {
    const issues = runAudit([
      makeBlock(0, 1, [{ op: 'equal', text: 'Section 7.3 Remedies' }], 'heading'),
      makeBlock(1, 1, [{ op: 'equal', text: '(a) Specific performance is available. (b) Injunctive relief is available.' }]),
      makeBlock(2, 2, [{ op: 'equal', text: 'See Section 7.3(a) and Section 7.3(c).' }]),
    ]);

    expect(issues.map((i) => i.targetKey)).toEqual(['section:7.3(c)']);
  });

  it('merges Word REF / NOTEREF field errors as error severity with reasonKind word_field_error', () => {
    const fieldRefs: WordFieldRef[] = [
      {
        kind: 'REF',
        targetName: '_Ref123456',
        cachedText: 'Error! Reference source not found.',
        missingTarget: true,
        hasCachedError: true,
        contextText: 'As described in Error! Reference source not found. above.',
        part: 'body',
      },
      {
        kind: 'REF',
        targetName: '_RefValid',
        cachedText: 'Section 4.1',
        missingTarget: false,
        hasCachedError: false,
        contextText: 'See Section 4.1.',
        part: 'body',
      },
    ];

    const issues = runAudit(
      [
        makeBlock(0, 1, [{ op: 'equal', text: 'Section 4.1 Fees' }], 'heading'),
        makeBlock(1, 3, [{ op: 'equal', text: 'As described in Error! Reference source not found. above.' }]),
      ],
      fieldRefs,
    );

    expect(issues).toHaveLength(1);
    expect(issues[0]).toMatchObject({
      severity: 'error',
      reasonKind: 'word_field_error',
      targetKey: 'field:_Ref123456',
      page: 3,
    });
  });
});
