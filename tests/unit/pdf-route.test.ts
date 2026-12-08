/** The server-side PDF route: what it accepts, what it refuses, streaming, rate limiting, and timeouts. */
import { describe, expect, it } from 'vitest';
import { DOCX_TYPE, handlePdfRequest, MAX_DOCX_BYTES, PDF_PATH } from '../../worker/pdf-route';

const SITE = 'https://redline.example';
const docx = new Uint8Array([0x50, 0x4b, 3, 4, 1, 2, 3]);
const pdfReply = (): Response => new Response(new TextEncoder().encode('%PDF-1.7 ...'), { status: 200, headers: { 'Content-Type': 'application/pdf' } });
const request = (init: Omit<RequestInit, 'headers'> & { headers?: Record<string, string | undefined> } = {}): Request => {
  const headers: Record<string, string> = { 'Content-Type': DOCX_TYPE, Origin: SITE };
  if (init.headers) {
    for (const [k, v] of Object.entries(init.headers)) {
      if (v === undefined) delete headers[k];
      else headers[k] = v;
    }
  }
  return new Request(SITE + PDF_PATH, { method: 'POST', body: docx, ...init, headers });
};

async function readStream(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  const reader = stream.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.byteLength;
  }
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.byteLength;
  }
  return out;
}

describe('PDF route', () => {
  it('streams the file to the converter and streams the PDF back, uncacheable', async () => {
    let received: Uint8Array | undefined;
    const response = await handlePdfRequest(request({ headers: { Origin: SITE, 'Sec-Fetch-Site': 'same-origin' } }), async (body) => {
      expect(body).toBeInstanceOf(ReadableStream);
      received = await readStream(body);
      return pdfReply();
    });
    expect(received).toEqual(docx);
    expect(response.status).toBe(200);
    expect(response.headers.get('Content-Type')).toBe('application/pdf');
    expect(response.headers.get('Cache-Control')).toBe('no-store');
    expect(await response.text()).toMatch(/^%PDF-/);
  });

  it('refuses missing Origin, null Origin, foreign Origin, and non-same-origin Sec-Fetch-Site without calling the converter', async () => {
    let called = 0;
    const never = async (): Promise<Response> => {
      called++;
      return pdfReply();
    };
    expect((await handlePdfRequest(request({ headers: { Origin: undefined } }), never)).status).toBe(403);
    expect((await handlePdfRequest(request({ headers: { Origin: 'null' } }), never)).status).toBe(403);
    expect((await handlePdfRequest(request({ headers: { Origin: 'https://elsewhere.example' } }), never)).status).toBe(403);
    expect((await handlePdfRequest(request({ headers: { 'Sec-Fetch-Site': 'cross-site' } }), never)).status).toBe(403);
    expect((await handlePdfRequest(request({ headers: { 'Sec-Fetch-Site': 'same-site' } }), never)).status).toBe(403);
    expect(called).toBe(0);
  });

  it('refuses anything but POST, other file types, empty and oversized files, without calling the converter', async () => {
    let called = 0;
    const never = async (): Promise<Response> => {
      called++;
      return pdfReply();
    };
    expect((await handlePdfRequest(new Request(SITE + PDF_PATH), never)).status).toBe(405);
    expect((await handlePdfRequest(request({ headers: { 'Content-Type': 'application/pdf' } }), never)).status).toBe(415);
    expect((await handlePdfRequest(request({ body: new Uint8Array(0) }), never)).status).toBe(400);
    expect((await handlePdfRequest(request({ body: new TextEncoder().encode('not a zip') }), never)).status).toBe(400);
    expect((await handlePdfRequest(request({ headers: { 'Content-Length': String(MAX_DOCX_BYTES + 1) } }), never)).status).toBe(413);
    const big = new Uint8Array(MAX_DOCX_BYTES + 1);
    big.set([0x50, 0x4b]);
    expect((await handlePdfRequest(request({ body: big }), never)).status).toBe(413);
    expect(called).toBe(0);
  });

  it('enforces the 30 MB byte cap mid-stream on chunked uploads without a Content-Length header', async () => {
    // Stream 1 MB chunks totaling 31 MB with no Content-Length header; must abort and return 413 once past MAX_DOCX_BYTES.
    const chunk = new Uint8Array(1024 * 1024);
    chunk.set([0x50, 0x4b]);
    let chunksSent = 0;
    const stream = new ReadableStream<Uint8Array>({
      pull(controller) {
        if (chunksSent >= 32) {
          controller.close();
          return;
        }
        chunksSent++;
        controller.enqueue(chunk);
      },
    });
    const req = new Request(SITE + PDF_PATH, {
      method: 'POST',
      headers: { 'Content-Type': DOCX_TYPE, Origin: SITE },
      body: stream,
      // @ts-expect-error Node undici requires duplex for ReadableStream request bodies.
      duplex: 'half',
    });
    let aborted = false;
    const response = await handlePdfRequest(req, async (body, meta) => {
      meta.signal.addEventListener('abort', () => {
        aborted = true;
      });
      await readStream(body);
      return pdfReply();
    });
    expect(response.status).toBe(413);
    expect(aborted).toBe(true);
  });

  it('streams the PDF response without buffering the entire body before returning headers', async () => {
    let releaseTail!: () => void;
    const tailReady = new Promise<void>((resolve) => {
      releaseTail = resolve;
    });
    const pdfStream = new ReadableStream<Uint8Array>({
      async start(controller) {
        controller.enqueue(new TextEncoder().encode('%PDF-1.7\n'));
        await tailReady;
        controller.enqueue(new TextEncoder().encode('body-tail'));
        controller.close();
      },
    });
    const response = await handlePdfRequest(request(), async (body) => {
      await readStream(body);
      return new Response(pdfStream, { status: 200, headers: { 'Content-Type': 'application/pdf' } });
    });
    // Headers arrive as soon as the 5-byte %PDF- prefix is verified, while the tail is still blocked.
    expect(response.status).toBe(200);
    releaseTail();
    expect(await response.text()).toBe('%PDF-1.7\nbody-tail');
  });

  it('rejects rate-limited requests with 429 and Retry-After without calling the converter', async () => {
    let called = 0;
    const response = await handlePdfRequest(
      request(),
      async () => {
        called++;
        return pdfReply();
      },
      { checkRateLimit: async () => ({ allowed: false, retryAfterSeconds: 42 }) },
    );
    expect(response.status).toBe(429);
    expect(response.headers.get('Retry-After')).toBe('42');
    expect(called).toBe(0);
  });

  it('aborts the converter and returns 504 when conversion exceeds timeoutMs', async () => {
    let aborted = false;
    const response = await handlePdfRequest(
      request(),
      async (_body, meta) =>
        await new Promise<Response>((_resolve, reject) => {
          meta.signal.addEventListener('abort', () => {
            aborted = true;
            reject(meta.signal.reason ?? new Error('aborted'));
          });
        }),
      { timeoutMs: 40 },
    );
    expect(aborted).toBe(true);
    expect(response.status).toBe(504);
  });

  it("passes on the converter's plain refusals and hides anything else", async () => {
    const refused = await handlePdfRequest(request(), async () => new Response('The document could not be converted to PDF.', { status: 422 }));
    expect(refused.status).toBe(422);
    expect(await refused.text()).toBe('The document could not be converted to PDF.');
    const crashed = await handlePdfRequest(request(), async () => new Response('Traceback: /tmp/c-abc/in.docx ...', { status: 500 }));
    expect(crashed.status).toBe(502);
    expect(await crashed.text()).toBe('The document could not be converted to PDF.');
    const down = await handlePdfRequest(request(), async () => {
      throw new Error('connection refused');
    });
    expect(down.status).toBe(502);
    expect(await down.text()).not.toContain('connection refused');
    const notPdf = await handlePdfRequest(request(), async () => new Response('<html>oops</html>', { status: 200 }));
    expect(notPdf.status).toBe(502);
  });

  it('handles PK and %PDF- magic bytes split across separate tiny chunks and propagates client abort', async () => {
    const upload = new ReadableStream<Uint8Array>({
      start(controller) {
        controller.enqueue(new Uint8Array([0x50]));
        controller.enqueue(new Uint8Array([0x4b, 3, 4]));
        controller.close();
      },
    });
    const req = new Request(SITE + PDF_PATH, {
      method: 'POST',
      headers: { 'Content-Type': DOCX_TYPE, Origin: SITE },
      body: upload,
      // @ts-expect-error Node undici requires duplex for ReadableStream request bodies.
      duplex: 'half',
    });
    const response = await handlePdfRequest(req, async (body) => {
      expect(await readStream(body)).toEqual(new Uint8Array([0x50, 0x4b, 3, 4]));
      const pdfStream = new ReadableStream<Uint8Array>({
        start(controller) {
          controller.enqueue(new TextEncoder().encode('%PD'));
          controller.enqueue(new TextEncoder().encode('F-1.7\nend'));
          controller.close();
        },
      });
      return new Response(pdfStream, { status: 200, headers: { 'Content-Type': 'application/pdf' } });
    });
    expect(response.status).toBe(200);
    expect(await response.text()).toBe('%PDF-1.7\nend');

    const clientAbort = new AbortController();
    let upstreamAborted = false;
    const abortedPromise = handlePdfRequest(
      request({ signal: clientAbort.signal }),
      async (_body, meta) =>
        await new Promise<Response>((_resolve, reject) => {
          meta.signal.addEventListener('abort', () => {
            upstreamAborted = true;
            reject(new Error('client aborted'));
          });
          clientAbort.abort();
        }),
    );
    await abortedPromise;
    expect(upstreamAborted).toBe(true);
  });

  it('aborts a stalled PDF response stream on timeout instead of hanging, and errors instead of silently truncating', async () => {
    // 1. Stalled before %PDF- prefix on a stream that ignores meta.signal -> must still return 504 promptly.
    const neverEndingBeforePrefix = new ReadableStream<Uint8Array>({
      pull() {
        return new Promise(() => {});
      },
    });
    const timedOut = await handlePdfRequest(
      request(),
      async (body) => {
        await readStream(body);
        return new Response(neverEndingBeforePrefix, { status: 200, headers: { 'Content-Type': 'application/pdf' } });
      },
      { timeoutMs: 40 },
    );
    expect(timedOut.status).toBe(504);

    // 2. Aborted mid-PDF stream -> downstream consumer must get an error, NEVER a silently truncated 200 OK stream.
    let sentPrefix = false;
    const stalledAfterPrefix = new ReadableStream<Uint8Array>({
      pull(controller) {
        if (!sentPrefix) {
          sentPrefix = true;
          controller.enqueue(new TextEncoder().encode('%PDF-1.7\n'));
          return;
        }
        return new Promise(() => {});
      },
    });
    const res = await handlePdfRequest(
      request(),
      async (body) => {
        await readStream(body);
        return new Response(stalledAfterPrefix, { status: 200, headers: { 'Content-Type': 'application/pdf' } });
      },
      { timeoutMs: 50 },
    );
    expect(res.status).toBe(200);
    await expect(res.text()).rejects.toThrow();

    // 3. 310-digit Content-Length (parses to Infinity) must be rejected immediately with 413 without calling converter.
    let called = 0;
    const hugeHeader = await handlePdfRequest(
      request({ headers: { 'Content-Length': '9'.repeat(310) } }),
      async () => {
        called++;
        return pdfReply();
      },
    );
    expect(hugeHeader.status).toBe(413);
    expect(called).toBe(0);
  });
});
