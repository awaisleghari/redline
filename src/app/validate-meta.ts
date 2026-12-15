/**
 * Lightweight upload metadata validation shared cleanly with the page thread
 * (no JSZip or XML dependencies).
 */
export const MAX_FILE_BYTES = 25 * 1024 * 1024;

export type FileKind = 'docx' | 'pdf';
export type PairKind = 'docx-docx' | 'pdf-pdf' | 'word-pdf';

/** What the page says when one or both uploads came with tracked changes. */
export const TRACKED_NOTICE = {
  original: 'The original already contained tracked changes. It was compared as if they had all been accepted.',
  modified: 'The modified document already contained tracked changes. It was compared as if they had all been accepted.',
  both: 'Both documents already contained tracked changes. They were compared as if those had all been accepted.',
} as const;

export const invalidDocxMessage = (role: 'original' | 'modified'): string =>
  `${role === 'original' ? 'The original' : 'The modified document'} could not be read as a Word document. It may be damaged, or not really a .docx file.`;

export const invalidPdfMessage = (role: 'original' | 'modified'): string =>
  `${role === 'original' ? 'The original' : 'The modified document'} could not be read as a PDF file.`;

export const encryptedPdfMessage = (role: 'original' | 'modified'): string =>
  `${role === 'original' ? 'The original' : 'The modified document'} is password-protected. Please save an unlocked PDF copy and upload that.`;

export const emptyPdfMessage = (role: 'original' | 'modified'): string =>
  `${role === 'original' ? 'The original' : 'The modified document'} has no readable pages.`;

export function fileKindOf(name: string): FileKind | undefined {
  const lower = name.toLowerCase();
  if (lower.endsWith('.docx')) return 'docx';
  if (lower.endsWith('.pdf')) return 'pdf';
  return undefined;
}

export function pairKindFor(original: FileKind, modified: FileKind): PairKind {
  if (original === 'docx' && modified === 'docx') return 'docx-docx';
  if (original === 'pdf' && modified === 'pdf') return 'pdf-pdf';
  return 'word-pdf';
}

/**
 * Estimates remaining client OCR scan seconds using a 12s/page initial baseline
 * calibrated to the measured running average as pages finish.
 */
export function estimateOcrRemainingSeconds(
  donePages: number,
  totalPages: number,
  elapsedOcrMs: number,
): number {
  const remaining = Math.max(0, totalPages - donePages);
  if (remaining === 0) return 0;
  if (donePages <= 0 || elapsedOcrMs <= 0) return Math.round(remaining * 12);
  const avgSecPerPage = elapsedOcrMs / 1000 / donePages;
  return Math.max(1, Math.round(remaining * avgSecPerPage));
}

/** Fast pre-read check from file name and size alone; returns undefined when acceptable. */
export function refusalForMeta(file: { name: string; size: number }, role: 'original' | 'modified'): string | undefined {
  const which = role === 'original' ? 'The original' : 'The modified document';
  const name = file.name.toLowerCase();
  if (name.endsWith('.doc')) return `${which} is an old-format Word file (.doc). Please open it in Word, save it as a Word Document (.docx), and upload that.`;
  if (!fileKindOf(name)) return `${which} is not a Word or PDF document. Only .docx and .pdf files can be compared.`;
  if (file.size > MAX_FILE_BYTES) return `${which} is larger than 25 MB, which is the limit for a comparison.`;
  if (file.size === 0) return `${which} is empty.`;
  return undefined;
}
