/**
 * Producer: a header or footer that no section refers to is never shown by
 * Word (it is left behind in a file when a section is deleted). The engine
 * copies such leftovers into its output. The outputs must hold nothing that is
 * not part of the document, so they are taken out: the part itself, its
 * relationships, the link to it from the main text's relationships, and its
 * content-type entry.
 */
const decoder = new TextDecoder();
const encoder = new TextEncoder();

function findKey(files: Map<string, Uint8Array>, wanted: string): string | undefined {
  if (files.has(wanted)) return wanted;
  const lower = wanted.toLowerCase();
  for (const name of files.keys()) if (name.toLowerCase() === lower) return name;
  return undefined;
}

export function dropUnusedHeadersAndFooters(files: Map<string, Uint8Array>): void {
  const mainName = [...files.keys()].find((name) => /^word\/document\d*\.xml$/i.test(name));
  const relsName = mainName && findKey(files, `word/_rels/${mainName.slice('word/'.length)}.rels`);
  if (!mainName || !relsName) return;
  const main = decoder.decode(files.get(mainName)!);
  const used = new Set([...main.matchAll(/<w:(?:header|footer)Reference\b[^>]*\br:id="([^"]+)"/gi)].map((m) => m[1]!));
  let rels = decoder.decode(files.get(relsName)!);
  const typesName = findKey(files, '[Content_Types].xml');
  let types = typesName ? decoder.decode(files.get(typesName)!) : '';
  let changed = false;
  for (const relationship of rels.match(/<Relationship\b[^>]*>/gi) ?? []) {
    if (!/Type="[^"]*\/(header|footer)"/i.test(relationship)) continue;
    const id = /\bId="([^"]+)"/i.exec(relationship)?.[1];
    const target = /\bTarget="([^"]+)"/i.exec(relationship)?.[1];
    if (!id || !target || used.has(id) || /TargetMode="External"/i.test(relationship)) continue;
    const part = target.startsWith('/') ? target.slice(1) : `word/${target}`;
    const name = findKey(files, part);
    // Another relationship may point at the same part and be in use: then the part stays, only this link goes.
    const sharedInUse = (rels.match(/<Relationship\b[^>]*>/gi) ?? []).some((other) => other !== relationship && /\bTarget="([^"]+)"/i.exec(other)?.[1] === target && used.has(/\bId="([^"]+)"/i.exec(other)?.[1] ?? ''));
    rels = rels.replace(relationship, '');
    changed = true;
    if (!name || sharedInUse) continue;
    files.delete(name);
    const partRels = findKey(files, name.replace(/([^/]+)$/, '_rels/$1.rels'));
    if (partRels) files.delete(partRels);
    types = types.replace(new RegExp(`<Override\\b[^>]*PartName="/${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`, 'i'), '');
  }
  if (!changed) return;
  files.set(relsName, encoder.encode(rels));
  if (typesName) files.set(typesName, encoder.encode(types));
}
