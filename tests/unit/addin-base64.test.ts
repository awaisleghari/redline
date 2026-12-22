import { describe, expect, it } from 'vitest';
import { base64ToBytes, bytesToBase64 } from '../../src/addin/base64';

describe('addin chunked base64 codec', () => {
  it('round-trips empty, short, and boundary-length payloads', () => {
    for (const length of [0, 1, 2, 3, 4, 5, 31, 32, 33, 30_719, 30_720, 30_721]) {
      const input = new Uint8Array(length);
      for (let i = 0; i < length; i++) input[i] = (i * 37 + 13) & 0xff;
      const encoded = bytesToBase64(input);
      expect(encoded).toBe(Buffer.from(input).toString('base64'));
      expect(base64ToBytes(encoded)).toEqual(input);
    }
  });

  it('round-trips all 256 byte values', () => {
    const all = new Uint8Array(256);
    for (let i = 0; i < 256; i++) all[i] = i;
    const encoded = bytesToBase64(all);
    expect(base64ToBytes(encoded)).toEqual(all);
  });

  it('strips ASCII whitespace before decoding', () => {
    const expected = new TextEncoder().encode('Redline Word Add-In Test Payload!');
    const b64 = Buffer.from(expected).toString('base64');
    const wrapped = `${b64.slice(0, 10)}\r\n  ${b64.slice(10, 24)}\n\t${b64.slice(24)} `;
    expect(base64ToBytes(wrapped)).toEqual(expected);
  });

  it('round-trips a 5 MB binary payload without overflowing the call stack', () => {
    const size = 5 * 1024 * 1024 + 17; // intentionally not divisible by 3 or chunk size
    const input = new Uint8Array(size);
    for (let i = 0; i < size; i += 997) {
      input[i] = (i * 19 + 7) & 0xff;
    }
    input[0] = 0x50; // 'P'
    input[1] = 0x4b; // 'K'
    input[size - 1] = 0xfe;

    const encoded = bytesToBase64(input);
    const decoded = base64ToBytes(encoded);
    expect(decoded.byteLength).toBe(size);
    expect(decoded[0]).toBe(0x50);
    expect(decoded[1]).toBe(0x4b);
    expect(decoded[size - 1]).toBe(0xfe);
    expect(decoded).toEqual(input);
  });

  it('throws a clear error on malformed Base64', () => {
    expect(() => base64ToBytes('abc')).toThrow(/base64/i);
    expect(() => base64ToBytes('ab$d')).toThrow(/base64/i);
    expect(() => base64ToBytes('a===')).toThrow(/base64/i);
    expect(() => base64ToBytes('ab=c')).toThrow(/base64/i);
  });
});
