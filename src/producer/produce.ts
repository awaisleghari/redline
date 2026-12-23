/**
 * Producer: make the tracked-changes Word file. Prepares the uploads for the
 * engine (explicit-spaces.ts), runs it, then gives
 * each kind of change its own author name (see label-authors.ts).
 */
import { compareDocuments } from 'docxodus/core';
import { unzip, zip } from '../common/zip';
import { acceptTrackedChangesInFiles } from './accept-changes';
import { freshRelationshipIdsInFiles } from './fresh-relationship-ids';
import { makeSpacesExplicitInFiles } from './explicit-spaces';
import { dropUnusedHeadersAndFooters } from './drop-unused-headers';
import { labelAuthors } from './label-authors';
import { repairNotes } from './repair-notes';
import { restorePictures } from './restore-pictures';
import { splitMixedFieldRunsInFiles } from './split-field-runs';
import { unwrapRowControlsInFiles } from './unwrap-row-controls';
import { repairParagraphProperties } from './repair-paragraphs';
import { realignRows } from './realign-rows';
import { refineChanges } from './refine-changes';
import { repairSeparators } from './repair-separators';
import { repairSectionReferences } from './repair-section-references';
import { REVISION_AUTHOR } from './protocol';

/** The engine must already be initialised. */
export async function produceTrackedChanges(original: Uint8Array, modified: Uint8Array): Promise<Uint8Array> {
  // The engine loses a document-wide "keep white space" setting; write it onto each piece of text first (explicit-spaces.ts).
  // Tracked changes already in an upload count as accepted (accept-changes.ts).
  // ...and table rows wrapped in content controls are unwrapped, which the engine cannot handle (unwrap-row-controls.ts).
  // ...and single runs mixing field markers (fldChar/instrText) with text are split per child element (split-field-runs.ts).
  // ...and internal reference names of the form the engine itself writes are replaced, or the engine's own collide with them (fresh-relationship-ids.ts).
  const prepare = async (upload: Uint8Array): Promise<{ bytes: Uint8Array; files: Map<string, Uint8Array> }> => {
    const files = await unzip(upload);
    let changed = false;
    if (acceptTrackedChangesInFiles(files)) changed = true;
    if (unwrapRowControlsInFiles(files)) changed = true;
    if (splitMixedFieldRunsInFiles(files)) changed = true;
    if (makeSpacesExplicitInFiles(files)) changed = true;
    if (freshRelationshipIdsInFiles(files)) changed = true;
    return { bytes: changed ? await zip(files) : upload, files };
  };
  const [preparedOriginal, preparedModified] = await Promise.all([prepare(original), prepare(modified)]);
  const result = await compareDocuments(preparedOriginal.bytes, preparedModified.bytes, { authorName: REVISION_AUTHOR });
  const files = await unzip(result);
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  const keyOf = <T>(map: Map<string, T>, wanted: string): string | undefined => {
    if (map.has(wanted)) return wanted;
    const lower = wanted.toLowerCase();
    for (const key of map.keys()) if (key.toLowerCase() === lower) return key;
    return undefined;
  };
  const getPart = <T>(map: Map<string, T>, wanted: string): T | undefined => {
    const key = keyOf(map, wanted);
    return key === undefined ? undefined : map.get(key);
  };
  // The engine's output, part by part: first repaired where the engine is known to go wrong, then relabelled.
  const parts = new Map<string, string>();
  for (const [name, bytes] of files) if (/^word\/[^/]+\.xml$/i.test(name)) parts.set(name, decoder.decode(bytes));
  for (const [name, xml] of repairNotes(parts)) parts.set(name, xml);
  const modifiedFiles = preparedModified.files;
  const originalFiles = preparedOriginal.files;
  // Pictures stored as text come out rewritten; they are given back the uploaded bytes (restore-pictures.ts).
  restorePictures(files, [originalFiles, modifiedFiles]);
  const modifiedMain = getPart(modifiedFiles, 'word/document.xml');
  const trackedMainKey = keyOf(parts, 'word/document.xml');
  const trackedMain = trackedMainKey ? parts.get(trackedMainKey) : undefined;
  if (modifiedMain && trackedMain && trackedMainKey) {
    const trackedNumberingXml = getPart(parts, 'word/numbering.xml');
    const modifiedNumbering = getPart(modifiedFiles, 'word/numbering.xml');
    const repaired = repairParagraphProperties(trackedMain, decoder.decode(modifiedMain), {
      trackedNumberingXml,
      modifiedNumberingXml: modifiedNumbering ? decoder.decode(modifiedNumbering) : undefined,
    });
    if (repaired) parts.set(trackedMainKey, repaired);
  }
  // A change of wording in a footnote or endnote separator, which the engine does not compare, is shown (repair-separators.ts).
  for (const name of ['word/footnotes.xml', 'word/endnotes.xml']) {
    const mineKey = keyOf(parts, name);
    const [mine, before, after] = [mineKey ? parts.get(mineKey) : undefined, getPart(originalFiles, name), getPart(modifiedFiles, name)];
    if (!mine || !mineKey || !before || !after) continue;
    const docXml = getPart(parts, 'word/document.xml') ?? '';
    const date = /\bw:date="([^"]+)"/.exec(docXml)?.[1] ?? new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    const repaired = repairSeparators(mine, decoder.decode(before), decoder.decode(after), date);
    if (repaired) parts.set(mineKey, repaired);
  }
  // Where a section break is shown removed and added, the engine names the wrong headers for later sections (repair-section-references.ts).
  const relsOf = (from: Map<string, Uint8Array>): string => decoder.decode(getPart(from, 'word/_rels/document.xml.rels') ?? new Uint8Array());
  const mainNowKey = keyOf(parts, 'word/document.xml');
  const mainNow = mainNowKey ? parts.get(mainNowKey) : undefined;
  const originalMain = getPart(originalFiles, 'word/document.xml');
  if (mainNow && mainNowKey && modifiedMain && originalMain) {
    const repaired = repairSectionReferences(mainNow, relsOf(files), { main: decoder.decode(originalMain), rels: relsOf(originalFiles) }, { main: decoder.decode(modifiedMain), rels: relsOf(modifiedFiles) });
    if (repaired) parts.set(mainNowKey, repaired);
  }
  // Text nobody changed is not shown removed and typed again: over-marked stretches are compared word by word (refine-changes.ts).
  for (const [name, xml] of parts) {
    if (!/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i.test(name)) continue;
    // (First the rows of changed tables are paired again by what they say: realign-rows.ts.)
    const realigned = realignRows(xml) ?? xml;
    const refined = refineChanges(realigned) ?? (realigned === xml ? undefined : realigned);
    if (refined) parts.set(name, refined);
  }
  for (const [name, xml] of parts) files.set(name, encoder.encode(labelAuthors(xml)));
  dropUnusedHeadersAndFooters(files);
  return zip(files);
}
