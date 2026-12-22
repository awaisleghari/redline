/**
 * OOXML Word field auditor for modified `.docx` uploads.
 *
 * Accepts tracked changes on an in-memory copy, gathers all surviving
 * `<w:bookmarkStart w:name="..."/>` names across body/footnotes/endnotes,
 * and walks both simple (`<w:fldSimple>`) and complex (`<w:fldChar>` +
 * `<w:instrText>`) `REF`, `NOTEREF`, and `PAGEREF` fields.
 *
 * TOC page-number fields (`PAGEREF _Toc...`) are skipped to avoid false noise.
 */
import { DOMParser } from '@xmldom/xmldom';
import { NS } from '../../common/namespaces';
import { unzip } from '../../common/zip';
import { acceptTrackedChangesInFiles } from '../accept-changes';
import type { WordFieldRef } from './types';

const W = NS.w;
const decoder = new TextDecoder();

const FIELD_INSTR_RE = /^\s*(REF|NOTEREF|PAGEREF)\s+(?:"([^"]+)"|([^\s\\]+))/i;
const WORD_ERROR_RE =
  /\b(?:Error!\s*(?:Reference source not found|Bookmark not defined)|Erreur\s*!\s*(?:Source du renvoi introuvable|Signet non d[eé]fini))/i;

interface RawField {
  instr: string;
  cachedText: string;
  contextText: string;
}

function isW(node: Node | null | undefined, localName?: string): node is Element {
  return (
    !!node &&
    node.nodeType === 1 &&
    (node as Element).namespaceURI === W &&
    (localName === undefined || (node as Element).localName === localName)
  );
}

function kids(parent: Element): Element[] {
  const out: Element[] = [];
  for (let n = parent.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1) out.push(n as Element);
  }
  return out;
}

function collectText(node: Element): string {
  let out = '';
  const walk = (el: Element): void => {
    for (const c of kids(el)) {
      if (isW(c, 't')) out += c.textContent ?? '';
      else if (isW(c, 'tab') || isW(c, 'br') || isW(c, 'cr')) out += ' ';
      else if (!isW(c, 'instrText') && !isW(c, 'delText')) walk(c);
    }
  };
  walk(node);
  return out;
}

function collectBookmarks(root: Element, out: Set<string>): void {
  const nodes = root.getElementsByTagNameNS(W, 'bookmarkStart');
  for (let i = 0; i < nodes.length; i++) {
    const el = nodes.item(i) as Element;
    const name = el.getAttributeNS(W, 'name') || el.getAttribute('w:name') || el.getAttribute('name') || '';
    if (name.trim()) out.add(name.trim().toLowerCase());
  }
}

function extractFieldsInPart(root: Element): RawField[] {
  const fields: RawField[] = [];
  const paragraphs = root.getElementsByTagNameNS(W, 'p');

  for (let pi = 0; pi < paragraphs.length; pi++) {
    const p = paragraphs.item(pi) as Element;
    const contextText = collectText(p).replace(/\s+/g, ' ').trim();

    // 1. Simple fields (<w:fldSimple w:instr="...">) without descending into nested <w:p>
    const walkSimple = (el: Element): void => {
      for (const c of kids(el)) {
        if (isW(c)) {
          if (c.localName === 'p') continue;
          if (c.localName === 'fldSimple') {
            const instr = c.getAttributeNS(W, 'instr') || c.getAttribute('w:instr') || '';
            if (instr.trim()) {
              fields.push({ instr, cachedText: collectText(c).trim(), contextText });
            }
          }
        }
        walkSimple(c);
      }
    };
    walkSimple(p);

    // 2. Complex fields (<w:fldChar begin|separate|end> + <w:instrText>) using a stack for nesting
    interface FieldFrame {
      phase: 'instr' | 'result';
      instr: string;
      cached: string;
    }
    const stack: FieldFrame[] = [];

    const walkRuns = (el: Element): void => {
      for (const c of kids(el)) {
        if (isW(c, 'p')) continue; // nested paragraph handled by outer loop
        if (isW(c, 'r')) {
          for (const rc of kids(c)) {
            if (!isW(rc)) continue;
            const rcName = rc.localName;
            if (rcName === 'fldChar') {
              const type = rc.getAttributeNS(W, 'fldCharType') || rc.getAttribute('w:fldCharType') || '';
              if (type === 'begin') {
                stack.push({ phase: 'instr', instr: '', cached: '' });
              } else if (type === 'separate' && stack.length > 0) {
                stack[stack.length - 1]!.phase = 'result';
              } else if (type === 'end' && stack.length > 0) {
                const done = stack.pop()!;
                if (done.instr.trim()) {
                  fields.push({
                    instr: done.instr,
                    cachedText: done.cached.replace(/\s+/g, ' ').trim(),
                    contextText,
                  });
                }
              }
            } else if (rcName === 'instrText' && stack.length > 0) {
              const top = stack[stack.length - 1]!;
              if (top.phase === 'instr') top.instr += rc.textContent ?? '';
            } else if (rcName === 't' && stack.length > 0) {
              const top = stack[stack.length - 1]!;
              if (top.phase === 'result') top.cached += rc.textContent ?? '';
            }
          }
        } else {
          walkRuns(c);
        }
      }
    };
    walkRuns(p);
  }

  return fields;
}

function findPart(files: Map<string, Uint8Array>, wanted: string): string | undefined {
  if (files.has(wanted)) return wanted;
  const lower = wanted.toLowerCase();
  for (const name of files.keys()) {
    if (name.toLowerCase() === lower) return name;
  }
  return undefined;
}

/**
 * Inspect the modified `.docx` bytes for `REF`, `NOTEREF`, and `PAGEREF` fields
 * whose target bookmark is missing or whose cached text shows a Word error.
 */
export async function extractWordFieldRefs(docxBytes: Uint8Array): Promise<WordFieldRef[]> {
  const files = await unzip(docxBytes);
  acceptTrackedChangesInFiles(files);

  const partSpecs: ReadonlyArray<{ path: string; part: WordFieldRef['part'] }> = [
    { path: 'word/document.xml', part: 'body' },
    { path: 'word/footnotes.xml', part: 'footnote' },
    { path: 'word/endnotes.xml', part: 'endnote' },
  ];

  const parsedParts: Array<{ part: WordFieldRef['part']; root: Element }> = [];
  const bookmarks = new Set<string>();
  const parser = new DOMParser();

  for (const spec of partSpecs) {
    const key = findPart(files, spec.path);
    if (!key) continue;
    const xml = decoder.decode(files.get(key)!);
    const root = parser.parseFromString(xml, 'application/xml').documentElement as unknown as Element;
    if (!root) continue;
    collectBookmarks(root, bookmarks);
    parsedParts.push({ part: spec.part, root });
  }

  const out: WordFieldRef[] = [];
  for (const { part, root } of parsedParts) {
    for (const raw of extractFieldsInPart(root)) {
      const m = FIELD_INSTR_RE.exec(raw.instr);
      if (!m) continue;
      const kind = m[1]!.toUpperCase() as WordFieldRef['kind'];
      const targetName = (m[2] ?? m[3] ?? '').trim();
      if (!targetName) continue;

      // Skip Word's auto-generated Table of Contents page-number fields.
      if (kind === 'PAGEREF' && /^_Toc/i.test(targetName)) continue;

      const missingTarget = !bookmarks.has(targetName.toLowerCase());
      const hasCachedError = WORD_ERROR_RE.test(raw.cachedText);

      out.push({
        kind,
        targetName,
        cachedText: raw.cachedText,
        missingTarget,
        hasCachedError,
        contextText: raw.contextText,
        part,
      });
    }
  }

  return out;
}
