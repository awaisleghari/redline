/**
 * Checks on an uploaded file before anything is compared. Plain-English
 * refusals for the cases version 1 does not handle (see PLAN.md, "Out of scope"),
 * and the notice for uploads that contain tracked changes.
 */
import { listZipEntries, unzip } from '../common/zip';
import { partHasTrackedChanges } from '../producer/accept-changes';
import { inspectPdfUpload } from './upload-inspect';
import { fileKindOf, invalidDocxMessage, MAX_FILE_BYTES, refusalForMeta, TRACKED_NOTICE } from './validate-meta';

export { MAX_FILE_BYTES, TRACKED_NOTICE };

/** Why a file was refused, in words for the user; undefined when it is acceptable. */
export async function refusalFor(file: { name: string; size: number; bytes: () => Promise<Uint8Array> }, role: 'original' | 'modified'): Promise<string | undefined> {
  const quick = refusalForMeta(file, role);
  if (quick) return quick;

  const bytes = await file.bytes();
  if (fileKindOf(file.name) === 'pdf') {
    const inspected = await inspectPdfUpload(bytes, role);
    return inspected.valid ? undefined : inspected.refusal;
  }

  let names: string[];
  try {
    names = await listZipEntries(bytes);
  } catch {
    return invalidDocxMessage(role);
  }
  const hasTypes = names.some((part) => part.toLowerCase() === '[content_types].xml');
  const hasDoc = names.some((part) => /^word\/document\d*\.xml$/i.test(part));
  if (!hasTypes || !hasDoc) return invalidDocxMessage(role);
  return undefined;
}

/**
 * Whether an upload already contains tracked changes of its own. Such a document
 * is compared as if they had all been accepted, as Word's own Compare does, and
 * the user is told so (owner's decision, 2026-11-24; before that it was refused).
 */
export async function containsTrackedChanges(docx: Uint8Array): Promise<boolean> {
  const decoder = new TextDecoder();
  for (const [, bytes] of await unzip(docx, (part) => /^word\/.+\.xml$/i.test(part))) {
    if (hasTrackedChanges(decoder.decode(bytes))) return true;
  }
  return false;
}

/** How much main text a Word file holds: the size of its text part, unpacked, in bytes (0 if it has none). */
export async function mainTextSize(docx: Uint8Array): Promise<number> {
  const docs = await unzip(docx, (part) => /^word\/document\d*\.xml$/i.test(part));
  for (const [name, bytes] of docs) if (name.toLowerCase() === 'word/document.xml') return bytes.length;
  for (const [, bytes] of docs) return bytes.length;
  return 0;
}

/** Whether one part of a Word file holds tracked-change markup of any kind (the Producer's own test, so the two cannot disagree). */
export function hasTrackedChanges(partXml: string): boolean {
  return partHasTrackedChanges(partXml);
}
