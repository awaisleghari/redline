/**
 * Stack-safe chunked Base64 <-> Uint8Array codec for multi-MB Office documents.
 *
 * Uses chunk sizes divisible by 3 (encode) and 4 (decode) so chunks concatenate
 * cleanly with no mid-stream padding and never hit `String.fromCharCode` argument
 * limits on 20–25 MB `.docx` or `.pdf` files.
 */

// 5,461 * 3 bytes: avoids mid-stream '=' padding and stays well under all JS engines' argument limits (~65k in Safari).
const ENCODE_CHUNK_BYTES = 16_383;
// 8,192 * 4 Base64 characters.
const DECODE_CHUNK_CHARS = 32_768;
const BASE64_PATTERN = /^[A-Za-z0-9+/]*={0,2}$/;

export function bytesToBase64(bytes: Uint8Array): string {
  if (bytes.byteLength === 0) return '';
  const parts: string[] = [];
  for (let offset = 0; offset < bytes.byteLength; offset += ENCODE_CHUNK_BYTES) {
    const end = Math.min(offset + ENCODE_CHUNK_BYTES, bytes.byteLength);
    const slice = bytes.subarray(offset, end);
    parts.push(btoa(String.fromCharCode.apply(null, slice as unknown as number[])));
  }
  return parts.join('');
}

export function base64ToBytes(base64: string): Uint8Array {
  const clean = base64.replace(/[\r\n\t ]+/g, '');
  if (clean.length === 0) return new Uint8Array(0);
  if (clean.length % 4 !== 0 || !BASE64_PATTERN.test(clean)) {
    throw new Error('Invalid Base64 data received.');
  }
  const padIdx = clean.indexOf('=');
  if (padIdx !== -1 && padIdx < clean.length - 2) {
    throw new Error('Invalid Base64 padding received.');
  }
  if (padIdx === clean.length - 2 && clean[clean.length - 1] !== '=') {
    throw new Error('Invalid Base64 padding received.');
  }

  const padding = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const outputLength = (clean.length / 4) * 3 - padding;
  const out = new Uint8Array(outputLength);

  let writeOffset = 0;
  for (let offset = 0; offset < clean.length; offset += DECODE_CHUNK_CHARS) {
    const end = Math.min(offset + DECODE_CHUNK_CHARS, clean.length);
    const binary = atob(clean.slice(offset, end));
    for (let i = 0; i < binary.length; i++) {
      out[writeOffset++] = binary.charCodeAt(i);
    }
  }
  return out;
}
