/** Sliding-window rate limiter used by the Cloudflare Worker to prevent abuse of the PDF converter. */
import { describe, expect, it } from 'vitest';
import { normalizeClientAddress, SlidingWindowRateLimiter } from '../../worker/rate-limit';

describe('normalizeClientAddress', () => {
  it('groups IPv6 addresses within the same /64 prefix regardless of compression or case', () => {
    expect(normalizeClientAddress('2001:db8:85a3:0001:1111:2222:3333:4444')).toBe('2001:0db8:85a3:0001::/64');
    expect(normalizeClientAddress('2001:DB8:85a3:1::9999')).toBe('2001:0db8:85a3:0001::/64');
    expect(normalizeClientAddress('2001:db8::1')).toBe('2001:0db8:0000:0000::/64');
    expect(normalizeClientAddress('2001:db8:0:0:aaaa:bbbb:cccc:dddd')).toBe('2001:0db8:0000:0000::/64');
    expect(normalizeClientAddress('::1')).toBe('0000:0000:0000:0000::/64');
  });

  it('unwraps IPv4-mapped IPv6 addresses, preserves IPv4, and falls back to unknown on empty input', () => {
    expect(normalizeClientAddress('::ffff:192.0.2.10')).toBe('192.0.2.10');
    expect(normalizeClientAddress('203.0.113.5')).toBe('203.0.113.5');
    expect(normalizeClientAddress('')).toBe('unknown');
    expect(normalizeClientAddress('   ')).toBe('unknown');
  });
});

describe('SlidingWindowRateLimiter', () => {
  it('allows up to maxRequests within windowMs and rejects the next with Retry-After', () => {
    let clock = 10_000;
    const limiter = new SlidingWindowRateLimiter({ maxRequests: 3, windowMs: 60_000, now: () => clock });

    expect(limiter.check('client-a').allowed).toBe(true);
    clock += 1_000;
    expect(limiter.check('client-a').allowed).toBe(true);
    clock += 1_000;
    expect(limiter.check('client-a').allowed).toBe(true);

    const blocked = limiter.check('client-a');
    expect(blocked.allowed).toBe(false);
    expect(blocked.retryAfterSeconds).toBe(58);
  });

  it('allows new requests once earlier timestamps slide out of the window', () => {
    let clock = 10_000;
    const limiter = new SlidingWindowRateLimiter({ maxRequests: 2, windowMs: 10_000, now: () => clock });

    expect(limiter.check('client-a').allowed).toBe(true); // t = 10_000
    clock = 14_000;
    expect(limiter.check('client-a').allowed).toBe(true); // t = 14_000
    expect(limiter.check('client-a').allowed).toBe(false);

    // At t = 20_000, the first request (t = 10_000) has expired; one slot opens.
    clock = 20_000;
    expect(limiter.check('client-a').allowed).toBe(true);
    expect(limiter.check('client-a').allowed).toBe(false);
  });

  it('tracks distinct clients independently', () => {
    const limiter = new SlidingWindowRateLimiter({ maxRequests: 1, windowMs: 60_000, now: () => 1_000 });
    expect(limiter.check('client-a').allowed).toBe(true);
    expect(limiter.check('client-a').allowed).toBe(false);
    expect(limiter.check('client-b').allowed).toBe(true);
  });

  it('caps tracked keys at maxKeys so memory cannot grow without bound', () => {
    let clock = 1_000;
    const limiter = new SlidingWindowRateLimiter({ maxRequests: 1, windowMs: 60_000, maxKeys: 3, now: () => clock });
    for (let i = 0; i < 10; i++) {
      clock += 100;
      expect(limiter.check(`ip-${i}`).allowed).toBe(true);
    }
    expect(limiter.size).toBeLessThanOrEqual(3);
  });
});
