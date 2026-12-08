/**
 * Shared, deliberately trivial helper: unzip a .docx into its parts.
 * Used by both the Producer and the Checker; it must contain no document logic.
 */
import JSZip from 'jszip';

/** Part name (no leading slash, e.g. "word/document.xml") to raw bytes. */
export type ZipEntries = Map<string, Uint8Array>;

export async function listZipEntries(bytes: Uint8Array): Promise<string[]> {
  const archive = await JSZip.loadAsync(bytes);
  return Object.entries(archive.files).flatMap(([name, file]) => (file.dir ? [] : [name]));
}

export async function unzip(bytes: Uint8Array, filter?: (name: string) => boolean): Promise<ZipEntries> {
  const archive = await JSZip.loadAsync(bytes);
  const selected = Object.entries(archive.files).filter(([name, file]) => !file.dir && (!filter || filter(name)));
  const pairs = await Promise.all(selected.map(async ([name, file]) => [name, await file.async('uint8array')] as const));
  return new Map(pairs);
}

export async function zip(entries: ZipEntries): Promise<Uint8Array> {
  const out = new JSZip();
  for (const [name, data] of entries) out.file(name, data);
  return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
