/**
 * Single-pass off-main-thread upload validation & inspection for the Producer's Web Worker.
 * Checks structure, detects tracked changes, and measures main text bytes without
 * decompressing binary assets such as word/media/*.
 */
import JSZip from 'jszip';
import { partHasTrackedChanges } from './accept-changes';

export interface UploadInspection {
  valid: boolean;
  hasTrackedChanges: boolean;
  mainTextBytes: number;
}

const decoder = new TextDecoder();

export async function inspectUploadBytes(bytes: Uint8Array): Promise<UploadInspection> {
  let archive: JSZip;
  try {
    archive = await JSZip.loadAsync(bytes);
  } catch {
    return { valid: false, hasTrackedChanges: false, mainTextBytes: 0 };
  }
  const names = Object.entries(archive.files).flatMap(([name, file]) => (file.dir ? [] : [name]));
  const hasTypes = names.some((name) => name.toLowerCase() === '[content_types].xml');
  const mainNames = names.filter((name) => /^word\/document\d*\.xml$/i.test(name));
  if (!hasTypes || mainNames.length === 0) return { valid: false, hasTrackedChanges: false, mainTextBytes: 0 };

  const xmlNames = names.filter((name) => /^word\/.+\.xml$/i.test(name));
  try {
    const decoded = await Promise.all(
      xmlNames.map(async (name) => ({ name, bytes: await archive.files[name]!.async('uint8array') })),
    );
    const preferredMain = decoded.find((entry) => entry.name.toLowerCase() === 'word/document.xml') ?? decoded.find((entry) => /^word\/document\d*\.xml$/i.test(entry.name));
    const mainTextBytes = preferredMain ? preferredMain.bytes.length : 0;
    const hasTracked = decoded.some((entry) => partHasTrackedChanges(decoder.decode(entry.bytes)));
    return { valid: true, hasTrackedChanges: hasTracked, mainTextBytes };
  } catch {
    return { valid: false, hasTrackedChanges: false, mainTextBytes: 0 };
  }
}
