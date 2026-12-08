/**
 * The Cloudflare Worker. Cloudflare serves the site's static files itself
 * (wrangler.jsonc, "assets"); this code handles the two addresses that are not
 * files: the PDF route, which passes a static redline to the converter
 * container, and the converter's state report.
 *
 * The container gets no access to the internet: it receives a file, converts
 * it and replies. Nothing is logged here (there is no console call), and
 * Cloudflare's own request logs are switched off in wrangler.jsonc.
 */
import { Container } from '@cloudflare/containers';
import { DOCX_TYPE, handlePdfRequest, PDF_PATH } from './pdf-route';
import { normalizeClientAddress, SlidingWindowRateLimiter, type RateLimitResult } from './rate-limit';
import { handleStateRequest, STATE_PATH } from './state-route';

// The containers library looks for this export when it controls a container's outgoing connections.
export { ContainerProxy } from '@cloudflare/containers';

const CONVERTER_PORT = 8080;
/** Ephemeral per-visitor cap: 20 PDF conversions per 10 minutes. */
const RATE_LIMIT_MAX = 20;
const RATE_LIMIT_WINDOW_MS = 10 * 60 * 1000;

function clientAddressFor(request: Request): string {
  const cf = request.headers.get('CF-Connecting-IP')?.trim();
  if (cf) return cf;
  const forwarded = request.headers.get('X-Forwarded-For')?.split(',')[0]?.trim();
  return forwarded || 'unknown';
}

export class PdfConverter extends Container {
  defaultPort = CONVERTER_PORT;
  /** Shut the converter down after a short idle spell (its disk goes with it); it starts again on demand. */
  // One minute (owner's decision, 3 December 2026; five until then): waking it costs a user about two seconds, so
  // little is gained by keeping it awake, and every minute awake is paid for.
  sleepAfter = '1m';
  enableInternet = false;
  // Which program converts is the container's own default (OnlyOffice's converter; see pdf-container/). To use
  // LibreOffice, which is installed beside it, add here:  envVars = { CONVERTER: 'libreoffice' };

  /** Ephemeral in-memory rate limiter (never persisted to storage, never wakes the container). */
  private readonly salt = crypto.randomUUID();
  private readonly rateLimiter = new SlidingWindowRateLimiter({ maxRequests: RATE_LIMIT_MAX, windowMs: RATE_LIMIT_WINDOW_MS });

  /** Check whether this visitor may convert another PDF. Calling this never starts or wakes the container. */
  async checkRateLimit(clientAddress: string): Promise<RateLimitResult> {
    const normalized = normalizeClientAddress(clientAddress);
    const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(`${this.salt}:${normalized}`));
    const key = Array.from(new Uint8Array(digest).subarray(0, 12), (b) => b.toString(16).padStart(2, '0')).join('');
    return this.rateLimiter.check(key);
  }

  /** The converter's three counts, or "asleep" when it is not running. Asking never starts it or keeps it awake. */
  async converterState(detail = false): Promise<string> {
    const container = this.ctx.container;
    if (!container?.running) return 'asleep';
    try {
      const reply = await container.getTcpPort(CONVERTER_PORT).fetch(detail ? 'http://converter/state-detail' : 'http://converter/state', { signal: AbortSignal.timeout(5000) });
      // A converter still running an older image does not know the detailed form.
      return reply.ok ? await reply.text() : 'unavailable';
    } catch {
      return 'unavailable';
    }
  }
}

interface Env {
  PDF_CONVERTER: DurableObjectNamespace<PdfConverter>;
  ASSETS: Fetcher;
}

/**
 * How many copies of the converter there are (wrangler.jsonc allows no more than this to run).
 * One: it converts two documents at a time and queues the rest, and a single copy means a
 * visitor making several PDFs never waits for, or pays for, a second machine to start.
 */
const INSTANCES = 1;
const converter = (env: Env, index: number): DurableObjectStub<PdfConverter> => env.PDF_CONVERTER.get(env.PDF_CONVERTER.idFromName(`instance-${index}`));

export default {
  async fetch(request: Request, env: Env): Promise<Response> {
    const path = new URL(request.url).pathname;
    if (path === PDF_PATH) {
      const stub = converter(env, 0);
      return handlePdfRequest(
        request,
        (docx, meta) =>
          stub.fetch(
            new Request('http://converter/convert', {
              method: 'POST',
              headers: { 'Content-Type': DOCX_TYPE },
              body: docx,
              signal: meta.signal,
            }),
          ),
        {
          checkRateLimit: () => stub.checkRateLimit(clientAddressFor(request)),
        },
      );
    }
    if (path === STATE_PATH) {
      return handleStateRequest(request, (detail) => Promise.all(Array.from({ length: INSTANCES }, (_, index) => converter(env, index).converterState(detail))));
    }
    return env.ASSETS.fetch(request);
  },
} satisfies ExportedHandler<Env>;
