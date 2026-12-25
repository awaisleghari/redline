/**
 * The compare flow must never release an output without a complete, passing
 * report from the Checker for that output.
 */
import { describe, expect, it } from 'vitest';
import { ProducerError, runComparison, runPdf, type FlowDependencies } from '../../src/app/flow';
import { CHECK_TITLES, CHECKS_FOR, type CheckId, type CheckReport, type OutputKind } from '../../src/checker';

const bytes = (text: string): Uint8Array => new TextEncoder().encode(text);
const DETAILS = { originalName: 'a.docx', modifiedName: 'b.docx', comparedAt: 'now' };
const COUNTS = { insertions: 1, deletions: 2, moves: 3, formattingChanges: 4 };

const report = (kind: OutputKind, failing: CheckId[] = [], claimPassed = failing.length === 0): CheckReport => ({
  output: kind,
  passed: claimPassed,
  checks: CHECKS_FOR[kind].map((id) => ({ id, title: CHECK_TITLES[id], passed: !failing.includes(id), failure: failing.includes(id) ? { message: 'wrong' } : undefined })),
});

const deps = (overrides: Partial<FlowDependencies> = {}): FlowDependencies => ({
  produce: async () => ({ trackedChanges: bytes('tracked'), engineMs: 5 }),
  makeStatic: async () => ({ staticRedline: bytes('static'), counts: COUNTS }),
  checkTracked: async () => report('tracked-changes'),
  checkStatic: async () => report('static-redline'),
  ...overrides,
});
const run = (overrides: Partial<FlowDependencies> = {}) => runComparison(bytes('a'), bytes('b'), DETAILS, deps(overrides));

describe('compare flow', () => {
  it('releases both outputs, and the counts, when every check passes', async () => {
    const result = await run();
    expect(result.tracked.file).toEqual(bytes('tracked'));
    expect(result.staticRedline.file).toEqual(bytes('static'));
    expect(result.counts).toEqual(COUNTS);
  });

  it('gives the Checker the raw uploads, the raw outputs, and the details from the page', async () => {
    const seen: unknown[] = [];
    await run({
      checkTracked: async (input) => (seen.push(input), report('tracked-changes')),
      checkStatic: async (input) => (seen.push(input), report('static-redline')),
    });
    expect(seen[0]).toEqual({ original: bytes('a'), modified: bytes('b'), output: bytes('tracked') });
    expect(seen[1]).toEqual({ original: bytes('a'), modified: bytes('b'), output: bytes('static'), ...DETAILS });
  });

  it.each(CHECKS_FOR['tracked-changes'])('withholds the tracked-changes file when its %s check fails, without affecting the static redline', async (id) => {
    const result = await run({ checkTracked: async () => report('tracked-changes', [id]) });
    expect(result.tracked.report.passed).toBe(false);
    expect(result.tracked.file).toBeUndefined();
    expect(result.staticRedline.file).toEqual(bytes('static'));
  });

  it.each(CHECKS_FOR['static-redline'])('withholds the static redline and the counts when its %s check fails', async (id) => {
    const result = await run({ checkStatic: async () => report('static-redline', [id]) });
    expect(result.staticRedline.report.passed).toBe(false);
    expect(result.staticRedline.file).toBeUndefined();
    expect(result.counts).toBeUndefined();
    expect(result.tracked.file).toEqual(bytes('tracked'));
  });

  it('withholds an output when the Checker crashes', async () => {
    const crash = async (): Promise<CheckReport> => {
      throw new Error('worker died');
    };
    const result = await run({ checkTracked: crash, checkStatic: crash });
    for (const reviewed of [result.tracked, result.staticRedline]) {
      expect(reviewed.report.passed).toBe(false);
      expect(reviewed.report.checks.every((c) => !c.passed)).toBe(true);
      expect(reviewed.file).toBeUndefined();
    }
  });

  it('withholds an output when a report claims to pass but contains a failed check', async () => {
    const result = await run({ checkTracked: async () => report('tracked-changes', ['structure'], true) });
    expect(result.tracked.report.passed).toBe(false);
    expect(result.tracked.file).toBeUndefined();
  });

  it('withholds an output when a report claims to pass but lists no checks, or not all of them', async () => {
    const none = await run({ checkTracked: async () => ({ output: 'tracked-changes', passed: true, checks: [] }) });
    expect(none.tracked.file).toBeUndefined();
    const partial = report('static-redline');
    partial.checks = partial.checks.filter((c) => c.id !== 'cover-page');
    const some = await run({ checkStatic: async () => partial });
    expect(some.staticRedline.file).toBeUndefined();
  });

  it('withholds an output whose report is for the other kind of output', async () => {
    const result = await run({ checkStatic: async () => report('tracked-changes') });
    expect(result.staticRedline.file).toBeUndefined();
  });

  it('withholds the static redline when it cannot be made, and still releases the tracked-changes file', async () => {
    const result = await run({
      makeStatic: async () => {
        throw new Error('conversion failed');
      },
    });
    expect(result.staticRedline.file).toBeUndefined();
    expect(result.staticRedline.report.passed).toBe(false);
    expect(result.tracked.file).toEqual(bytes('tracked'));
  });

  it('reports a failure to compare as such and never calls the Checker', async () => {
    let checked = false;
    const attempt = run({
      produce: async () => {
        throw new Error('engine failed');
      },
      checkTracked: async () => {
        checked = true;
        return report('tracked-changes');
      },
    });
    await expect(attempt).rejects.toBeInstanceOf(ProducerError);
    expect(checked).toBe(false);
  });

  it('starts checkTracked and makeStatic concurrently once produce finishes, and keeps independent failure isolation', async () => {
    let releaseCheck!: () => void;
    let makeStaticStarted = false;
    const resultPromise = run({
      checkTracked: () =>
        new Promise<CheckReport>((resolve) => {
          releaseCheck = () => resolve(report('tracked-changes'));
        }),
      makeStatic: async () => {
        makeStaticStarted = true;
        return { staticRedline: bytes('static'), counts: COUNTS };
      },
    });
    // Flush microtasks after produce() resolves so both checkTracked and makeStatic have launched:
    for (let i = 0; i < 6; i++) await Promise.resolve();
    expect(makeStaticStarted).toBe(true);
    releaseCheck();
    const result = await resultPromise;
    expect(result.tracked.file).toEqual(bytes('tracked'));
    expect(result.staticRedline.file).toEqual(bytes('static'));
  });

  it('does not call fallbackProduce when primary passes both checks, and reports usedFallback: false', async () => {
    let fallbackCalled = false;
    const result = await run({
      fallbackProduce: async () => {
        fallbackCalled = true;
        return { trackedChanges: bytes('fallback'), engineMs: 9 };
      },
    });
    expect(fallbackCalled).toBe(false);
    expect(result.usedFallback).toBe(false);
    expect(result.tracked.file).toEqual(bytes('tracked'));
  });

  it('falls back and releases with usedFallback: true when primary throws and fallback passes the Checker', async () => {
    const result = await run({
      produce: async () => {
        throw new Error('rust panic');
      },
      fallbackProduce: async () => ({ trackedChanges: bytes('fallback'), engineMs: 12 }),
    });
    expect(result.usedFallback).toBe(true);
    expect(result.tracked.file).toEqual(bytes('fallback'));
    expect(result.staticRedline.file).toEqual(bytes('static'));
    expect(result.engineMs).toBe(12);
  });

  it('falls back when primary fails the Checker, and releases fallback only if it passes the Checker', async () => {
    const result = await run({
      fallbackProduce: async () => ({ trackedChanges: bytes('fallback'), engineMs: 15 }),
      checkTracked: async ({ output }) =>
        new TextDecoder().decode(output) === 'fallback'
          ? report('tracked-changes')
          : report('tracked-changes', ['structure']),
    });
    expect(result.usedFallback).toBe(true);
    expect(result.tracked.file).toEqual(bytes('fallback'));
    expect(result.staticRedline.file).toEqual(bytes('static'));
  });

  it('withholds outputs when both primary and fallback fail the Checker', async () => {
    const result = await run({
      fallbackProduce: async () => ({ trackedChanges: bytes('fallback'), engineMs: 15 }),
      checkTracked: async () => report('tracked-changes', ['structure']),
    });
    expect(result.usedFallback).toBe(false);
    expect(result.tracked.file).toBeUndefined();
    expect(result.tracked.report.passed).toBe(false);
  });

  it('never releases fallback output without passing the Checker when primary threw', async () => {
    const result = await run({
      produce: async () => {
        throw new Error('wasm trap');
      },
      fallbackProduce: async () => ({ trackedChanges: bytes('fallback'), engineMs: 15 }),
      checkTracked: async () => report('tracked-changes', ['structure']),
      checkStatic: async () => report('static-redline', ['cover-page']),
    });
    expect(result.usedFallback).toBe(true);
    expect(result.tracked.file).toBeUndefined();
    expect(result.staticRedline.file).toBeUndefined();
    expect(result.counts).toBeUndefined();
  });
});

describe('PDF flow', () => {
  const convert = async (): Promise<Uint8Array> => bytes('%PDF-');
  const pass = async (): Promise<CheckReport> => report('pdf');

  it('offers the PDF and says it matched when its check passes, giving the Checker the redline and the PDF', async () => {
    let seen: unknown;
    const result = await runPdf(bytes('static'), {
      convert,
      check: async (input) => {
        seen = input;
        return report('pdf');
      },
    });
    expect(result.file).toEqual(bytes('%PDF-'));
    expect(result.matched).toBe(true);
    expect(seen).toEqual({ staticRedline: bytes('static'), pdf: bytes('%PDF-') });
  });

  // Owner's decision, 2026-12-01: the PDF is a conversion of a redline the Checker has passed, and is not refused
  // because the comparison of the PDF itself did not match. The result of the comparison is still reported.
  it.each(CHECKS_FOR.pdf)('still offers the PDF when its %s comparison fails, and says it did not match', async (id) => {
    const result = await runPdf(bytes('static'), { convert, check: async () => report('pdf', [id]) });
    expect(result.file).toEqual(bytes('%PDF-'));
    expect(result.matched).toBe(false);
    expect(result.report.passed).toBe(false);
  });

  it('never says a PDF matched unless the report is a complete, passing PDF report', async () => {
    const crashed = await runPdf(bytes('static'), {
      convert,
      check: async () => {
        throw new Error('worker died');
      },
    });
    expect(crashed.file).toEqual(bytes('%PDF-'));
    expect(crashed.matched).toBe(false);
    expect((await runPdf(bytes('static'), { convert, check: async () => report('static-redline') })).matched).toBe(false);
    expect((await runPdf(bytes('static'), { convert, check: async () => ({ output: 'pdf', passed: true, checks: [] }) })).matched).toBe(false);
    const oneFailed = report('pdf');
    oneFailed.checks[0]!.passed = false;
    expect((await runPdf(bytes('static'), { convert, check: async () => oneFailed })).matched).toBe(false);
    const notPassed = report('pdf');
    notPassed.passed = false;
    expect((await runPdf(bytes('static'), { convert, check: async () => notPassed })).matched).toBe(false);
  });

  it('offers nothing when the server fails or returns something that is not a PDF', async () => {
    const serverDown = await runPdf(bytes('static'), {
      convert: async () => {
        throw new Error('The document could not be converted to PDF.');
      },
      check: pass,
    });
    expect(serverDown.file).toBeUndefined();
    expect(serverDown.matched).toBe(false);
    expect(serverDown.report.checks[0]!.failure!.message).toContain('The PDF could not be made');

    const notPdf = await runPdf(bytes('static'), { convert: async () => bytes('<html>busy</html>'), check: pass });
    expect(notPdf.file).toBeUndefined();
    expect(notPdf.matched).toBe(false);
  });
});
