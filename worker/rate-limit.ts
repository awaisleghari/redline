/**
 * Ephemeral in-memory sliding-window rate limiter.
 *
 * Keeps only short-lived timestamps in memory, bounded by maxKeys, with no
 * logging or disk persistence. Used by the Cloudflare Worker to prevent
 * automated scripts from running up container time on /api/pdf.
 */

export interface RateLimitOptions {
  /** Maximum number of allowed requests per key within windowMs. */
  maxRequests: number;
  /** Length of the sliding window in milliseconds. */
  windowMs: number;
  /** Maximum distinct keys tracked at once to bound memory usage. */
  maxKeys?: number;
  /** Clock source (defaults to Date.now; injectable for deterministic tests). */
  now?: () => number;
}

export interface RateLimitResult {
  allowed: boolean;
  retryAfterSeconds: number;
}

/**
 * Normalize a client IP address for rate-limit keying:
 * - IPv6 addresses are collapsed to their canonical /64 network prefix so
 *   rotating the lower 64 interface-identifier bits cannot bypass the limit.
 * - IPv4-mapped IPv6 addresses (::ffff:a.b.c.d) are unwrapped to IPv4.
 * - Empty or whitespace-only inputs become 'unknown'.
 */
export function normalizeClientAddress(raw: string): string {
  let addr = raw.trim();
  if (!addr) return 'unknown';
  if (addr.startsWith('[') && addr.endsWith(']')) addr = addr.slice(1, -1);
  const zone = addr.indexOf('%');
  if (zone !== -1) addr = addr.slice(0, zone);
  addr = addr.trim().toLowerCase();
  if (!addr) return 'unknown';
  if (!addr.includes(':')) return addr;

  const v4Mapped = /^::ffff:(\d{1,3}(?:\.\d{1,3}){3})$/.exec(addr);
  if (v4Mapped) return v4Mapped[1]!;

  // Expand :: shorthand into 8 zero-padded 4-hex-digit groups.
  const halves = addr.split('::');
  if (halves.length > 2) return addr;
  const left = halves[0] ? halves[0].split(':') : [];
  const right = halves.length === 2 && halves[1] ? halves[1].split(':') : [];
  const missing = 8 - (left.length + right.length);
  if (missing < 0 || (halves.length === 1 && missing !== 0)) return addr;
  const groups = [...left, ...Array<string>(missing).fill('0'), ...right];
  if (groups.length !== 8 || !groups.every((g) => /^[0-9a-f]{1,4}$/.test(g))) return addr;
  return `${groups.slice(0, 4).map((g) => g.padStart(4, '0')).join(':')}::/64`;
}

export class SlidingWindowRateLimiter {
  private readonly maxRequests: number;
  private readonly windowMs: number;
  private readonly maxKeys: number;
  private readonly now: () => number;
  private readonly hits = new Map<string, number[]>();

  constructor(options: RateLimitOptions) {
    this.maxRequests = options.maxRequests;
    this.windowMs = options.windowMs;
    this.maxKeys = options.maxKeys ?? 10_000;
    this.now = options.now ?? Date.now;
  }

  get size(): number {
    return this.hits.size;
  }

  check(key: string): RateLimitResult {
    const current = this.now();
    const cutoff = current - this.windowMs;
    const existing = this.hits.get(key);
    const recent = existing ? existing.filter((t) => t > cutoff) : [];

    if (recent.length >= this.maxRequests) {
      // Refresh key recency in the Map while keeping its active timestamps.
      this.hits.delete(key);
      this.hits.set(key, recent);
      const oldest = recent[0]!;
      const retryAfterSeconds = Math.max(1, Math.ceil((oldest + this.windowMs - current) / 1000));
      return { allowed: false, retryAfterSeconds };
    }

    recent.push(current);
    this.hits.delete(key);
    this.hits.set(key, recent);

    if (this.hits.size > this.maxKeys) {
      this.prune(cutoff);
    }

    return { allowed: true, retryAfterSeconds: 0 };
  }

  private prune(cutoff: number): void {
    // First drop keys whose timestamps have all expired.
    for (const [key, timestamps] of this.hits) {
      const last = timestamps[timestamps.length - 1];
      if (last === undefined || last <= cutoff) {
        this.hits.delete(key);
      }
      if (this.hits.size <= this.maxKeys) return;
    }
    // If still over cap, evict least-recently-seen keys (Map iteration order).
    for (const key of this.hits.keys()) {
      this.hits.delete(key);
      if (this.hits.size <= this.maxKeys) return;
    }
  }
}
