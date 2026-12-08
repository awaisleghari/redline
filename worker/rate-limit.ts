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
