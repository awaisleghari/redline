import { expect, it, vi } from 'vitest';
import { convertedPairs } from '../pdf/redline-fixtures';
import { convertToPdf } from '../pdf/container';

// Exercise the scheduler separately from the real Docker suites.
vi.mock('../../src/producer/produce', () => ({ produceTrackedChanges: async (input: Uint8Array) => input }));
vi.mock('../../src/producer/make-static-redline', () => ({ makeStaticRedline: async (docx: Uint8Array) => ({ docx }) }));
vi.mock('../pdf/container', () => ({ convertToPdf: vi.fn() }));

const documents = [1, 2, 3, 4, 5].map(id => ({ original: Uint8Array.of(id), modified: Uint8Array.of(id) }));

it('keeps two slots busy, preserves order and checks the odd final document', async () => {
  let active = 0;
  let peak = 0;
  let release!: () => void;
  const first = new Promise<void>(resolve => { release = resolve; });
  vi.mocked(convertToPdf).mockImplementation(async input => {
    peak = Math.max(peak, ++active);
    try {
      if (input[0] === 1) await first;
      if (input[0] === 2) release();
      return input;
    } finally {
      active--;
    }
  });
  const seen = [];
  for await (const { pair, pdf } of convertedPairs(documents)) {
    expect(pdf).toEqual(pair.original);
    seen.push(pdf[0]);
  }
  expect(seen).toEqual([1, 2, 3, 4, 5]);
  expect(peak).toBe(2);
  expect(active).toBe(0);
}, 5000);

it.each([1, 2, 5])('propagates a conversion failure at position %i', async position => {
  vi.mocked(convertToPdf).mockImplementation(async input => {
    if (input[0] === position) throw new Error('conversion failed');
    return input;
  });
  const consume = async () => {
    for await (const result of convertedPairs(documents)) expect(result.pdf).toEqual(result.pair.original);
  };
  await expect(consume()).rejects.toThrow('conversion failed');
});

it('waits for outstanding work when a consumer stops early', async () => {
  let finished = false;
  vi.mocked(convertToPdf).mockImplementation(async input => {
    if (input[0] === 2) {
      await new Promise<void>(resolve => setImmediate(resolve));
      finished = true;
    }
    return input;
  });
  const results = convertedPairs(documents);
  expect((await results.next()).done).toBe(false);
  expect(finished).toBe(false);
  await results.return(undefined);
  expect(finished).toBe(true);
});
