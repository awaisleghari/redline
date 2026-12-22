import { makeStaticRedline } from '../../src/producer/make-static-redline';
import { produceTrackedChanges } from '../../src/producer/produce';
import { convertToPdf } from './container';

const COVER = { originalName: 'original.docx', modifiedName: 'modified.docx', comparedAt: '23 November 2026 at 14:05 (UTC+00:00)' };

export async function staticRedline(original: Uint8Array, modified: Uint8Array): Promise<Uint8Array> {
  return (await makeStaticRedline(await produceTrackedChanges(original, modified), original, COVER)).docx;
}

// Keep the shared Docxodus runtime serial. Start each conversion as soon as
// its redline is ready, with at most two outstanding (the converter's slots).
// Consume in input order and drain on a failed producer, consumer or request.
export async function* convertedPairs<T extends { original: Uint8Array; modified: Uint8Array }>(documents: T[]) {
  const convert = async (pair: T, redline: Uint8Array) => {
    try {
      return { ok: true as const, value: { pair, redline, pdf: await convertToPdf(redline) } };
    } catch (error) {
      // Attach the handler immediately, even if an earlier request is still running.
      return { ok: false as const, error };
    }
  };
  const pending: ReturnType<typeof convert>[] = [];
  try {
    for (const pair of documents) {
      const redline = await staticRedline(pair.original, pair.modified);
      pending.push(convert(pair, redline));
      if (pending.length === 2) {
        const result = await pending.shift()!;
        if (!result.ok) throw result.error;
        yield result.value;
      }
    }
    for (const request of pending) {
      const result = await request;
      if (!result.ok) throw result.error;
      yield result.value;
    }
  } finally {
    await Promise.all(pending);
  }
}
