import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { convertToPdf } from './container';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '23 November 2026 at 14:05 (UTC+00:00)' };

export async function staticRedline(original: Uint8Array, modified: Uint8Array): Promise<Uint8Array> {
  return (await makeStaticRedline(await produceTrackedChanges(original, modified), original, COVER)).docx;
}

// Produce redlines serially (one shared Docxodus runtime). Keep at most
// two conversions in flight, matching the converter's two slots. Drain
// both before leaving a batch, even when a conversion fails.
export async function* convertedPairs<T extends { original: Uint8Array; modified: Uint8Array }>(documents: T[]) {
  for (let i = 0; i < documents.length; i += 2) {
    const batch = [];
    for (const pair of documents.slice(i, i + 2)) {
      const redline = await staticRedline(pair.original, pair.modified);
      batch.push({ pair, redline });
    }
    const results = await Promise.allSettled(batch.map(async ({ pair, redline }) => ({
      pair, redline, pdf: await convertToPdf(redline),
    })));
    for (const result of results) {
      if (result.status === 'rejected') throw result.reason;
      yield result.value;
    }
  }
}
