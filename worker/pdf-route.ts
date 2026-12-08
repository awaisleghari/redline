/**
 * The one server-side step in the product: turn a static redline into a PDF.
 *
 * This module is plain web-standard code (Request in, Response out) so that the
 * same logic runs on Cloudflare (worker/index.ts), in local development and in
 * the tests. It keeps nothing and logs nothing: there is no console call here
 * or anywhere on the path.
 *
 * Both the uploaded Word document and the returned PDF are streamed rather than
 * buffered whole in memory, keeping Worker RAM well below the 128 MB isolate
 * limit even under concurrent large documents.
 */

export const PDF_PATH = '/api/pdf';
export const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
/** A little above the page's 25 MB upload limit: a static redline is slightly larger than the documents it is made from. */
export const MAX_DOCX_BYTES = 30 * 1024 * 1024;
/** Slightly above the container's 120 s conversion timeout so the container's own refusal arrives first. */
export const DEFAULT_TIMEOUT_MS = 130_000;

export interface ConvertMeta {
  signal: AbortSignal;
}

/** Sends a Word file stream to the converter and returns its reply. */
export type Converter = (docx: ReadableStream<Uint8Array>, meta: ConvertMeta) => Promise<Response>;

export interface PdfRouteOptions {
  /** Optional per-visitor rate limit check run before reading the body or waking the converter. */
  checkRateLimit?: () => Promise<{ allowed: boolean; retryAfterSeconds?: number }>;
  /** Maximum milliseconds to wait for the converter before aborting and answering 504. */
  timeoutMs?: number;
}

const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46, 0x2d] as const; // %PDF-

const plain = (status: number, message: string, extra: Record<string, string> = {}): Response =>
  new Response(message, { status, headers: { 'Content-Type': 'text/plain; charset=utf-8', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff', ...extra } });

function firstBytes(chunks: Uint8Array[], count: number): Uint8Array {
  const out = new Uint8Array(count);
  let offset = 0;
  for (const chunk of chunks) {
    const take = Math.min(chunk.byteLength, count - offset);
    out.set(chunk.subarray(0, take), offset);
    offset += take;
    if (offset >= count) break;
  }
  return out;
}

async function peekChunks(
  reader: ReadableStreamDefaultReader<Uint8Array>,
  minBytes: number,
  options: { maxBytes?: number; signal?: AbortSignal } = {},
): Promise<{ chunks: Uint8Array[]; total: number; oversized: boolean }> {
  const { maxBytes, signal } = options;
  const chunks: Uint8Array[] = [];
  let total = 0;
  const onAbort = (): void => {
    void reader.cancel(signal?.reason ?? new Error('aborted')).catch(() => {});
  };
  if (signal) {
    if (signal.aborted) {
      onAbort();
      throw signal.reason ?? new Error('aborted');
    }
    signal.addEventListener('abort', onAbort, { once: true });
  }
  try {
    while (total < minBytes) {
      const { done, value } = await reader.read();
      if (signal?.aborted) throw signal.reason ?? new Error('aborted');
      if (done) break;
      if (!value || value.byteLength === 0) continue;
      total += value.byteLength;
      if (maxBytes !== undefined && total > maxBytes) {
        await reader.cancel().catch(() => {});
        return { chunks: [], total, oversized: true };
      }
      chunks.push(value);
    }
    return { chunks, total, oversized: false };
  } finally {
    if (signal) signal.removeEventListener('abort', onAbort);
  }
}

/** The reply to a request for PDF_PATH. Never throws. */
export async function handlePdfRequest(request: Request, convert: Converter, options: PdfRouteOptions = {}): Promise<Response> {
  if (request.method !== 'POST') return plain(405, 'Send the document with POST.', { Allow: 'POST' });

  // Only this site's own page may use the converter.
  const expectedOrigin = new URL(request.url).origin;
  const origin = request.headers.get('Origin');
  if (origin !== expectedOrigin) return plain(403, 'The converter can only be used from this site.');
  const fetchSite = request.headers.get('Sec-Fetch-Site');
  if (fetchSite !== null && fetchSite !== 'same-origin') return plain(403, 'The converter can only be used from this site.');

  if ((request.headers.get('Content-Type') ?? '').split(';')[0]!.trim() !== DOCX_TYPE) return plain(415, 'Only Word documents (.docx) can be converted.');
  const rawLength = request.headers.get('Content-Length');
  const declared = rawLength !== null && /^\d+$/.test(rawLength.trim()) ? Number(rawLength.trim()) : NaN;
  if (!Number.isNaN(declared) && declared > MAX_DOCX_BYTES) return plain(413, 'The file is too large to convert.');

  if (options.checkRateLimit) {
    let limit: { allowed: boolean; retryAfterSeconds?: number };
    try {
      limit = await options.checkRateLimit();
    } catch {
      return plain(503, 'The converter is busy. Please try again in a moment.');
    }
    if (!limit.allowed) {
      const retryAfter = String(Math.max(1, Math.ceil(limit.retryAfterSeconds ?? 60)));
      return plain(429, 'Too many PDF requests. Please wait a moment and try again.', { 'Retry-After': retryAfter });
    }
  }

  if (!request.body) return plain(400, 'No file was sent.');

  const uploadReader = request.body.getReader();
  let uploadPeek: { chunks: Uint8Array[]; total: number; oversized: boolean };
  try {
    uploadPeek = await peekChunks(uploadReader, 2, { maxBytes: MAX_DOCX_BYTES });
  } catch {
    await uploadReader.cancel().catch(() => {});
    return plain(400, 'The file could not be read.');
  }
  if (uploadPeek.oversized) return plain(413, 'The file is too large to convert.');
  if (uploadPeek.total === 0) return plain(400, 'No file was sent.');
  if (uploadPeek.total < 2) {
    await uploadReader.cancel().catch(() => {});
    return plain(400, 'The file is not a Word document.');
  }
  const head = firstBytes(uploadPeek.chunks, 2);
  if (head[0] !== 0x50 || head[1] !== 0x4b) {
    await uploadReader.cancel().catch(() => {});
    return plain(400, 'The file is not a Word document.');
  }

  const abortController = new AbortController();
  let timedOut = false;
  let oversized = false;
  const timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS;
  const timer = setTimeout(() => {
    timedOut = true;
    abortController.abort(new Error('timeout'));
  }, timeoutMs);
  const onRequestAbort = (): void => {
    abortController.abort(request.signal.reason ?? new Error('aborted'));
  };
  if (request.signal.aborted) onRequestAbort();
  else request.signal.addEventListener('abort', onRequestAbort, { once: true });

  let extraCleanup: (() => void) | undefined;
  const cleanup = (): void => {
    clearTimeout(timer);
    request.signal.removeEventListener('abort', onRequestAbort);
    extraCleanup?.();
    extraCleanup = undefined;
  };

  let bytesSent = uploadPeek.total;
  let initialIndex = 0;
  const uploadStream = new ReadableStream<Uint8Array>({
    async pull(controller) {
      if (initialIndex < uploadPeek.chunks.length) {
        controller.enqueue(uploadPeek.chunks[initialIndex++]!);
        return;
      }
      for (;;) {
        const { done, value } = await uploadReader.read();
        if (done) {
          controller.close();
          return;
        }
        if (!value || value.byteLength === 0) continue;
        bytesSent += value.byteLength;
        if (bytesSent > MAX_DOCX_BYTES) {
          oversized = true;
          abortController.abort(new Error('oversized'));
          await uploadReader.cancel().catch(() => {});
          controller.error(new Error('oversized'));
          return;
        }
        controller.enqueue(value);
        return;
      }
    },
    async cancel() {
      await uploadReader.cancel().catch(() => {});
    },
  });

  let converted: Response;
  try {
    converted = await convert(uploadStream, { signal: abortController.signal });
  } catch {
    cleanup();
    await uploadReader.cancel().catch(() => {});
    if (oversized) return plain(413, 'The file is too large to convert.');
    if (timedOut) return plain(504, 'The PDF conversion took too long. Please try again.');
    return plain(502, 'The PDF converter could not be reached. Please try again in a moment.');
  }

  if (oversized) {
    cleanup();
    await converted.body?.cancel().catch(() => {});
    return plain(413, 'The file is too large to convert.');
  }

  if (!converted.ok) {
    await uploadReader.cancel().catch(() => {});
    // Pass on the converter's own plain refusals; anything else becomes a general message.
    const known = [400, 413, 415, 422, 503].includes(converted.status);
    const bodyText = known ? await converted.text().catch(() => '') : '';
    if (!known) await converted.body?.cancel().catch(() => {});
    cleanup();
    return plain(known ? converted.status : 502, known && bodyText ? bodyText : 'The document could not be converted to PDF.');
  }

  if (!converted.body) {
    cleanup();
    await uploadReader.cancel().catch(() => {});
    return plain(502, 'The document could not be converted to PDF.');
  }

  const pdfReader = converted.body.getReader();
  let pdfPeek: { chunks: Uint8Array[]; total: number; oversized: boolean };
  try {
    pdfPeek = await peekChunks(pdfReader, PDF_MAGIC.length, { signal: abortController.signal });
  } catch {
    cleanup();
    await pdfReader.cancel().catch(() => {});
    if (timedOut) return plain(504, 'The PDF conversion took too long. Please try again.');
    return plain(502, 'The document could not be converted to PDF.');
  }
  if (pdfPeek.total < PDF_MAGIC.length) {
    cleanup();
    await pdfReader.cancel().catch(() => {});
    return plain(502, 'The document could not be converted to PDF.');
  }
  const start = firstBytes(pdfPeek.chunks, PDF_MAGIC.length);
  for (let i = 0; i < PDF_MAGIC.length; i++) {
    if (start[i] !== PDF_MAGIC[i]) {
      cleanup();
      await pdfReader.cancel().catch(() => {});
      return plain(502, 'The document could not be converted to PDF.');
    }
  }

  let pdfInitialIndex = 0;
  const pdfStream = new ReadableStream<Uint8Array>({
    start(controller) {
      const onPdfAbort = (): void => {
        const reason = abortController.signal.reason ?? new Error('aborted');
        void pdfReader.cancel(reason).catch(() => {});
        try {
          controller.error(reason);
        } catch {
          // Stream may already be closed or errored.
        }
        cleanup();
      };
      if (abortController.signal.aborted) {
        onPdfAbort();
      } else {
        abortController.signal.addEventListener('abort', onPdfAbort, { once: true });
        extraCleanup = () => abortController.signal.removeEventListener('abort', onPdfAbort);
      }
    },
    async pull(controller) {
      if (abortController.signal.aborted) {
        const reason = abortController.signal.reason ?? new Error('aborted');
        cleanup();
        await pdfReader.cancel(reason).catch(() => {});
        controller.error(reason);
        return;
      }
      if (pdfInitialIndex < pdfPeek.chunks.length) {
        controller.enqueue(pdfPeek.chunks[pdfInitialIndex++]!);
        return;
      }
      try {
        for (;;) {
          if (abortController.signal.aborted) {
            const reason = abortController.signal.reason ?? new Error('aborted');
            cleanup();
            await pdfReader.cancel(reason).catch(() => {});
            controller.error(reason);
            return;
          }
          const { done, value } = await pdfReader.read();
          if (abortController.signal.aborted) {
            const reason = abortController.signal.reason ?? new Error('aborted');
            cleanup();
            await pdfReader.cancel(reason).catch(() => {});
            controller.error(reason);
            return;
          }
          if (done) {
            cleanup();
            controller.close();
            return;
          }
          if (!value || value.byteLength === 0) continue;
          controller.enqueue(value);
          return;
        }
      } catch (error) {
        cleanup();
        controller.error(error);
      }
    },
    async cancel() {
      cleanup();
      await pdfReader.cancel().catch(() => {});
    },
  });

  return new Response(pdfStream, {
    status: 200,
    headers: { 'Content-Type': 'application/pdf', 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff' },
  });
}
