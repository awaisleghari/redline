/**
 * Lightweight upload metadata validation shared cleanly with the page thread
 * (no JSZip or XML dependencies).
 */
export const MAX_FILE_BYTES = 25 * 1024 * 1024;

/** What the page says when one or both uploads came with tracked changes. */
export const TRACKED_NOTICE = {
  original: 'The original already contained tracked changes. It was compared as if they had all been accepted.',
  modified: 'The modified document already contained tracked changes. It was compared as if they had all been accepted.',
  both: 'Both documents already contained tracked changes. They were compared as if those had all been accepted.',
} as const;

export const invalidDocxMessage = (role: 'original' | 'modified'): string =>
  `${role === 'original' ? 'The original' : 'The modified document'} could not be read as a Word document. It may be damaged, or not really a .docx file.`;

/** Fast pre-read check from file name and size alone; returns undefined when acceptable. */
export function refusalForMeta(file: { name: string; size: number }, role: 'original' | 'modified'): string | undefined {
  const which = role === 'original' ? 'The original' : 'The modified document';
  const name = file.name.toLowerCase();
  if (name.endsWith('.doc')) return `${which} is an old-format Word file (.doc). Please open it in Word, save it as a Word Document (.docx), and upload that.`;
  if (!name.endsWith('.docx')) return `${which} is not a Word document. Only .docx files can be compared.`;
  if (file.size > MAX_FILE_BYTES) return `${which} is larger than 25 MB, which is the limit for a comparison.`;
  if (file.size === 0) return `${which} is empty.`;
  return undefined;
}
