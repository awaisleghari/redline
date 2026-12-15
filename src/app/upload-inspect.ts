/**
 * App-layer PDF upload header and encryption inspection using PDF.js.
 * Refuses missing `%PDF-` headers, password-protected PDFs (`PasswordException`),
 * and 0-page / unreadable PDFs with plain-English messages.
 */
import { pdfjs } from './pdf-raster';
import { emptyPdfMessage, encryptedPdfMessage, invalidPdfMessage } from './validate-meta';

export type PdfInspectionResult =
  | { valid: true; pageCount: number }
  | { valid: false; refusal: string };

const HEADER_BYTES = new TextEncoder().encode('%PDF-');
const MAX_HEADER_SEARCH = 1024;

export function hasPdfHeader(bytes: Uint8Array): boolean {
  const limit = Math.min(bytes.length, MAX_HEADER_SEARCH);
  outer: for (let i = 0; i <= limit - HEADER_BYTES.length; i++) {
    for (let j = 0; j < HEADER_BYTES.length; j++) {
      if (bytes[i + j] !== HEADER_BYTES[j]) continue outer;
    }
    return true;
  }
  return false;
}

function hasEncryptIndirectRef(bytes: Uint8Array): boolean {
  const slice = bytes.subarray(0, Math.min(bytes.length, 65_536));
  const text = new TextDecoder('latin1').decode(slice);
  if (/\/Encrypt\s+\d+\s+\d+\s+R\b/.test(text)) return true;
  if (bytes.length > 65_536) {
    const tail = new TextDecoder('latin1').decode(bytes.subarray(bytes.length - 65_536));
    if (/\/Encrypt\s+\d+\s+\d+\s+R\b/.test(tail)) return true;
  }
  return false;
}

function hasEncryptDictionary(bytes: Uint8Array): boolean {
  const slice = bytes.subarray(0, Math.min(bytes.length, 65_536));
  const text = new TextDecoder('latin1').decode(slice);
  if (/\/Encrypt\b/.test(text)) return true;
  if (bytes.length > 65_536) {
    const tail = new TextDecoder('latin1').decode(bytes.subarray(bytes.length - 65_536));
    if (/\/Encrypt\b/.test(tail)) return true;
  }
  return false;
}

export async function inspectPdfUpload(
  bytes: Uint8Array,
  role: 'original' | 'modified',
): Promise<PdfInspectionResult> {
  if (!hasPdfHeader(bytes)) {
    return { valid: false, refusal: invalidPdfMessage(role) };
  }

  const loadingTask = pdfjs.getDocument({
    data: bytes.slice(),
    useWorkerFetch: false,
    verbosity: 0,
  });

  try {
    const doc = await loadingTask.promise;
    if (hasEncryptIndirectRef(bytes)) {
      return { valid: false, refusal: encryptedPdfMessage(role) };
    }
    const pageCount = doc.numPages;
    if (!Number.isFinite(pageCount) || pageCount < 1) {
      return { valid: false, refusal: emptyPdfMessage(role) };
    }
    return { valid: true, pageCount };
  } catch (error) {
    const errName =
      error !== null && typeof error === 'object' ? (error as { name?: unknown }).name : undefined;
    const errMsg = error instanceof Error ? error.message : String(error);
    if (
      errName === 'PasswordException' ||
      /password|encrypted/i.test(errMsg) ||
      hasEncryptDictionary(bytes)
    ) {
      return { valid: false, refusal: encryptedPdfMessage(role) };
    }
    return { valid: false, refusal: invalidPdfMessage(role) };
  } finally {
    try {
      await loadingTask.destroy();
    } catch {
      // Ignore cleanup failure after refusal
    }
  }
}
