/**
 * Producer: an upload that already contains tracked changes is compared as if
 * every one of them had been accepted, as Word's own Compare does (the owner's
 * decision of 2026-11-24). This module makes that accepted copy. It is used
 * for everything the Producer reads from an upload: the copy given to the
 * engine, and the original's formatting and numbering for the static redline.
 *
 * The Checker never sees this copy. It reads the uploads as uploaded, with its
 * own separate implementation of "accepted", so a mistake here shows up as an
 * output that does not match and is withheld.
 */
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';
import { unzip, zip } from '../common/zip';

const W = NS.w;
const W_STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main';
const isWordNs = (ns: string | null | undefined): boolean => ns === W || ns === W_STRICT;
type El = Element;

/** Wrappers whose content stays when accepted, and those whose content goes. */
const KEPT_WRAPPERS = new Set(['ins', 'moveTo']);
const REMOVED_WRAPPERS = new Set(['del', 'moveFrom']);
/** Records of what properties used to be: the present properties are the accepted ones. */
const CHANGE_RECORDS = new Set(['rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tblPrExChange', 'tcPrChange', 'trPrChange', 'tblGridChange', 'numberingChange']);
/** Zero-width markers that exist only alongside tracked changes. */
const MARKERS = /^(moveFromRange|moveToRange|customXml(Ins|Del|MoveFrom|MoveTo)Range)(Start|End)$/;
/** Property containers in which w:ins / w:del are a flag on the owner (a paragraph mark, a row), not a wrapper round content. */
const FLAG_PARENTS = new Set(['rPr', 'trPr', 'tcPr', 'numPr', 'tblPrEx']);
/** Zero-width things Word writes between paragraphs: they hold no content and do not stop two paragraphs joining. */
const BETWEEN_PARAGRAPHS = /^(bookmarkStart|bookmarkEnd|proofErr|permStart|permEnd|commentRangeStart|commentRangeEnd|(moveFrom|moveTo)Range(Start|End)|customXml(Ins|Del|MoveFrom|MoveTo)Range(Start|End))$/;

/** Any tracked-change markup, whatever the namespace prefix. */
const TRACKED_NAMES = '(?:ins|del|moveFrom|moveTo|delText|delInstrText|cellIns|cellDel|cellMerge|numberingChange|(?:rPr|pPr|sectPr|tblPr|tblPrEx|tcPr|trPr|tblGrid)Change|customXml(?:Ins|Del|MoveFrom|MoveTo)Range(?:Start|End)|move(?:From|To)Range(?:Start|End))';
/** Word's own markup namespace, in its usual and its "strict" form. */
const WORD_NAMESPACE = /xmlns(?::([A-Za-z_][\w.-]*))?\s*=\s*["'](?:http:\/\/schemas\.openxmlformats\.org\/wordprocessingml\/2006\/main|http:\/\/purl\.oclc\.org\/ooxml\/wordprocessingml\/main)["']/g;
/** Markup inside a comment or a CDATA section is not markup. */
const withoutAsides = (xml: string): string => xml.replace(/<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>/g, '');
/**
 * Whether one part holds tracked-change markup. The page uses this same test.
 * Only elements of Word's own markup count, whatever prefix the file gives it: a drawing has elements of
 * the same names that mean something else (a freeform shape's outline is drawn with "moveTo").
 */
export function partHasTrackedChanges(xml: string): boolean {
  const text = withoutAsides(xml);
  const prefixes = new Set<string>();
  for (const declaration of text.matchAll(WORD_NAMESPACE)) prefixes.add(declaration[1] ?? '');
  if (prefixes.size === 0) return false;
  const named = [...prefixes].filter((prefix) => prefix !== '').map((prefix) => prefix.replace(/[.-]/g, '\\$&'));
  const alternatives = [...(named.length > 0 ? [`(?:${named.join('|')}):`] : []), ...(prefixes.has('') ? [''] : [])];
  return new RegExp(`<(?:${alternatives.join('|')})${TRACKED_NAMES}[\\s/>]`).test(text);
}
/** The parts looked at: everything under word/, including a template's building blocks. */
const WORD_PART = /^word\/.+\.xml$/i;

const isW = (node: Node | null | undefined, name?: string): node is El => !!node && node.nodeType === 1 && isWordNs((node as El).namespaceURI) && (name === undefined || (node as El).localName === name);
const children = (element: El): El[] => {
  const out: El[] = [];
  for (let n = element.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as El);
  return out;
};
const remove = (element: El): void => void element.parentNode?.removeChild(element);
const unwrap = (element: El): void => {
  const parent = element.parentNode!;
  while (element.firstChild) parent.insertBefore(element.firstChild, element);
  parent.removeChild(element);
};
const flagOn = (owner: El | undefined, names: string[]): El | undefined => (owner ? children(owner).find((c) => isW(c) && names.includes(c.localName!)) : undefined);

/** Accept every tracked change inside `root` in place (handles both transitional and strict WordprocessingML). */
export function acceptChangesInElement(root: El): void {
  const all = (): El[] => {
    const out: El[] = [];
    const walk = (node: El): void => {
      for (let n = node.firstChild; n; n = n.nextSibling) {
        if (n.nodeType !== 1) continue;
        const el = n as El;
        if (isWordNs(el.namespaceURI)) out.push(el);
        walk(el);
      }
    };
    walk(root);
    return out;
  };

  const CUSTOM_XML_RANGE = /^customXml(Ins|Del|MoveFrom|MoveTo)Range(Start|End)$/;
  const customXmlIdOf = (el: El): string =>
    el.getAttributeNS(W, 'id') || el.getAttributeNS(W_STRICT, 'id') || el.getAttribute('w:id') || el.getAttribute('id') || '';
  const orphanedCustomXmlIds = new Set<string>();
  const collectCustomXmlIds = (node: El): void => {
    if (isWordNs(node.namespaceURI) && CUSTOM_XML_RANGE.test(node.localName!)) {
      const id = customXmlIdOf(node);
      if (id) orphanedCustomXmlIds.add(id);
    }
    for (let n = node.firstChild; n; n = n.nextSibling) {
      if (n.nodeType === 1) collectCustomXmlIds(n as El);
    }
  };

  // 1. Rows and cells: a deleted row or cell goes; an inserted one simply stays.
  for (const row of all().filter((e) => e.localName === 'tr')) {
    const trPr = children(row).find((c) => isW(c, 'trPr'));
    if (flagOn(trPr, ['del'])) {
      collectCustomXmlIds(row);
      remove(row);
    }
  }
  for (const cell of all().filter((e) => e.localName === 'tc')) {
    const tcPr = children(cell).find((c) => isW(c, 'tcPr'));
    if (flagOn(tcPr, ['cellDel'])) {
      collectCustomXmlIds(cell);
      remove(cell);
    }
  }

  // A table left with no row at all is gone (every one of its rows was deleted),
  // looking inside w:sdt/w:customXml wrappers (e.g. repeating sections) just like accept.rs.
  const tblHasRow = (container: El): boolean => {
    for (const c of children(container)) {
      if (!isW(c)) continue;
      if (c.localName === 'tr') return true;
      if (c.localName === 'sdt') {
        const sc = children(c).find((x) => isW(x, 'sdtContent'));
        if (sc && tblHasRow(sc)) return true;
      } else if (c.localName === 'customXml' && tblHasRow(c)) {
        return true;
      }
    }
    return false;
  };
  for (const table of all().filter((e) => e.localName === 'tbl')) {
    if (table.parentNode && !tblHasRow(table)) {
      collectCustomXmlIds(table);
      remove(table);
    }
  }

  // Recursive helper: true when an element inside w:p leaves nothing once removed wrappers are dropped.
  const leavesNothingInP = (c: El): boolean => {
    if (!isWordNs(c.namespaceURI)) return false;
    const n = c.localName!;
    if (n === 'pPr' || REMOVED_WRAPPERS.has(n) || BETWEEN_PARAGRAPHS.test(n)) return true;
    if (n === 'hyperlink' || n === 'smartTag' || n === 'customXml' || n === 'sdt') {
      const inner = n === 'sdt' ? children(c).find((x) => isW(x, 'sdtContent')) : c;
      if (!inner) return false;
      let sawChild = false;
      let sawRemoved = false;
      for (const ch of children(inner)) {
        if (n === 'customXml' && isW(ch, 'customXmlPr')) continue;
        sawChild = true;
        if (!leavesNothingInP(ch)) return false;
        const cn = ch.localName!;
        if (REMOVED_WRAPPERS.has(cn) || cn === 'hyperlink' || cn === 'smartTag' || cn === 'customXml' || cn === 'sdt') {
          sawRemoved = true;
        }
      }
      return sawChild && sawRemoved;
    }
    return false;
  };

  // 2. Paragraph marks: a deleted (or moved-away) mark joins its paragraph to the next one, which keeps its own properties.
  //    Done before the deleted text is removed, last paragraph first, so that a run of deleted marks collapses correctly.
  const paragraphs = all().filter((e) => e.localName === 'p');
  for (let i = paragraphs.length - 1; i >= 0; i--) {
    const paragraph = paragraphs[i]!;
    const pPr = children(paragraph).find((c) => isW(c, 'pPr'));
    const markProperties = pPr && children(pPr).find((c) => isW(c, 'rPr'));
    if (!flagOn(markProperties, ['del', 'moveFrom'])) continue;
    // What the paragraph would join: the next thing with content, stepping over the zero-width markers Word leaves
    // between paragraphs (bookmarks, comment and permission ranges, proofing marks, move ranges).
    let next: Node | null = paragraph.nextSibling;
    while (next && !(next.nodeType === 1 && !(isW(next) && BETWEEN_PARAGRAPHS.test((next as El).localName!)))) next = next.nextSibling;
    // Into a content control or custom XML block: its first paragraph.
    for (let block = next as El | null; block && isW(block) && (block.localName === 'sdt' || block.localName === 'customXml'); block = next as El | null) {
      const inner: El | undefined = block.localName === 'sdt' ? children(block).find((c) => isW(c, 'sdtContent')) : block;
      next = (inner && children(inner).find((c) => isW(c) && !['sdtPr', 'sdtEndPr', 'customXmlPr'].includes(c.localName!) && !BETWEEN_PARAGRAPHS.test(c.localName!))) ?? null;
    }
    if (!isW(next, 'p')) {
      // Nothing to join it to: it is the last paragraph of a cell, a note or the text, or a table follows. If nothing of it
      // remains (everything in it is deleted or moved away), it goes whole, provided its container still ends properly:
      // a table follows it, or a paragraph stands before it.
      const kept = children(paragraph).some((c) => !leavesNothingInP(c));
      let previous: Node | null = paragraph.previousSibling;
      while (previous && !(previous.nodeType === 1 && !(isW(previous) && BETWEEN_PARAGRAPHS.test((previous as El).localName!)))) previous = previous.previousSibling;
      if (!kept && (isW(next, 'tbl') || isW(previous, 'p'))) {
        collectCustomXmlIds(paragraph);
        remove(paragraph);
      }
      continue;
    }
    const target = next;
    const targetProperties = children(target).find((c) => isW(c, 'pPr'));
    const before = targetProperties ? targetProperties.nextSibling : target.firstChild;
    for (const child of children(paragraph)) {
      if (isW(child, 'pPr')) continue;
      target.insertBefore(child, before);
    }
    remove(paragraph);
  }

  // 2b. Drop w:sdt / w:customXml blocks whose paragraphs are all wholly deleted/movedFrom
  //     (e.g. a table of contents struck out and replaced) when their parent keeps other blocks.
  const wrapperIsWhollyDeleted = (wrapper: El): boolean => {
    const inner = wrapper.localName === 'sdt' ? children(wrapper).find((c) => isW(c, 'sdtContent')) : wrapper;
    if (!inner) return false;
    let sawDeletedP = false;
    for (const c of children(inner)) {
      if (!isW(c)) return false;
      const n = c.localName!;
      if (wrapper.localName === 'customXml' && n === 'customXmlPr') continue;
      if (BETWEEN_PARAGRAPHS.test(n)) continue;
      if (n === 'p') {
        const pPr = children(c).find((x) => isW(x, 'pPr'));
        const hasSect = !!pPr && children(pPr).some((x) => isW(x, 'sectPr'));
        const markProps = pPr && children(pPr).find((x) => isW(x, 'rPr'));
        const delMark = !!flagOn(markProps, ['del', 'moveFrom']);
        const kept = children(c).some((x) => !leavesNothingInP(x));
        if (!delMark || kept || hasSect) return false;
        sawDeletedP = true;
      } else if (n === 'sdt' || n === 'customXml') {
        if (!wrapperIsWhollyDeleted(c)) return false;
        sawDeletedP = true;
      } else {
        return false;
      }
    }
    return sawDeletedP;
  };
  for (const wrapper of all().filter((e) => e.localName === 'sdt' || e.localName === 'customXml').reverse()) {
    if (!wrapper.parentNode || !wrapperIsWhollyDeleted(wrapper)) continue;
    const parent = wrapper.parentNode as El;
    const hasSiblingBlock = children(parent).some((sib) => sib !== wrapper && isW(sib) && (sib.localName === 'p' || sib.localName === 'tbl' || ((sib.localName === 'sdt' || sib.localName === 'customXml') && !wrapperIsWhollyDeleted(sib))));
    if (hasSiblingBlock) {
      collectCustomXmlIds(wrapper);
      remove(wrapper);
    }
  }

  // Drop any orphaned customXml*RangeStart/End left outside a structurally removed element
  // so its ID never stays stuck in activeDelIds and wipes later surviving fields.
  if (orphanedCustomXmlIds.size > 0) {
    for (const el of all()) {
      if (el.parentNode && CUSTOM_XML_RANGE.test(el.localName!) && orphanedCustomXmlIds.has(customXmlIdOf(el))) {
        remove(el);
      }
    }
  }

  // 3. Content: deleted and moved-away content goes; inserted and moved-in content stays, unwrapped.
  //    First record w:sdt / w:customXml shells whose opening edge sits inside a deleted/movedFrom customXml range.
  const activeDelIds = new Set<string>();
  const deletedCustomXmlWrappers: El[] = [];
  const collectDeletedCustomXml = (node: El): void => {
    for (let n = node.firstChild; n; n = n.nextSibling) {
      if (n.nodeType !== 1) continue;
      const el = n as El;
      if (isWordNs(el.namespaceURI)) {
        const name = el.localName!;
        const id = customXmlIdOf(el);
        if (name === 'customXmlDelRangeStart' || name === 'customXmlMoveFromRangeStart') {
          activeDelIds.add(id);
        } else if (name === 'customXmlDelRangeEnd' || name === 'customXmlMoveFromRangeEnd') {
          activeDelIds.delete(id);
        } else if ((name === 'sdt' || name === 'customXml') && activeDelIds.size > 0) {
          deletedCustomXmlWrappers.push(el);
        }
      }
      collectDeletedCustomXml(el);
    }
  };
  collectDeletedCustomXml(root);

  const nonEmptyLinksBefore = new Set(all().filter((e) => e.localName === 'hyperlink' && children(e).length > 0));
  for (const element of all()) {
    if (!element.parentNode) continue;
    const name = element.localName!;
    const parent = element.parentNode as El;
    const isFlag = isW(parent) && FLAG_PARENTS.has(parent.localName!);
    if (REMOVED_WRAPPERS.has(name)) {
      remove(element); // as a wrapper: with its content; as a flag left on a mark that could not go: just the flag
    } else if (KEPT_WRAPPERS.has(name)) {
      if (isFlag) remove(element);
      else unwrap(element);
    } else if (name === 'cellIns' || name === 'cellMerge' || CHANGE_RECORDS.has(name) || MARKERS.test(name)) {
      remove(element);
    }
  }
  // Unwrap deleted w:sdt / w:customXml shells (reverse document order for nesting) so no empty shell remains.
  for (const wrapper of deletedCustomXmlWrappers.reverse()) {
    if (!wrapper.parentNode) continue;
    const parent = wrapper.parentNode as El;
    if (wrapper.localName === 'sdt') {
      const content = children(wrapper).find((c) => isW(c, 'sdtContent'));
      if (content) {
        while (content.firstChild) parent.insertBefore(content.firstChild, wrapper);
      }
      parent.removeChild(wrapper);
    } else {
      for (const ch of children(wrapper)) {
        if (!isW(ch, 'customXmlPr')) parent.insertBefore(ch, wrapper);
      }
      parent.removeChild(wrapper);
    }
  }
  // Prune any w:hyperlink emptied by removing its deleted content (reverse order handles nested hyperlinks).
  for (const link of all().filter((e) => e.localName === 'hyperlink').reverse()) {
    if (link.parentNode && nonEmptyLinksBefore.has(link) && children(link).length === 0) remove(link);
  }
}

export function acceptChangesInPart(xml: string): string {
  if (!partHasTrackedChanges(xml)) return xml;
  const document = new DOMParser().parseFromString(xml, 'application/xml');
  acceptChangesInElement(document.documentElement as unknown as El);
  return new XMLSerializer().serializeToString(document);
}

/** Whether an already-unzipped package holds tracked changes in any of its Word parts. */
export function hasTrackedChangesInFiles(files: Map<string, Uint8Array>): boolean {
  const decoder = new TextDecoder();
  for (const [name, bytes] of files) if (WORD_PART.test(name) && partHasTrackedChanges(decoder.decode(bytes))) return true;
  return false;
}

/** Whether a Word file holds tracked changes in any of its parts. */
export async function hasTrackedChanges(docx: Uint8Array): Promise<boolean> {
  return hasTrackedChangesInFiles(await unzip(docx, (name) => WORD_PART.test(name)));
}

/** Accept every tracked change inside an already-unzipped package map; returns whether any part changed. */
export function acceptTrackedChangesInFiles(files: Map<string, Uint8Array>): boolean {
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  let changed = false;
  for (const [name, bytes] of files) {
    if (!WORD_PART.test(name)) continue;
    const xml = decoder.decode(bytes);
    const accepted = acceptChangesInPart(xml);
    if (accepted !== xml) {
      files.set(name, encoder.encode(accepted));
      changed = true;
    }
  }
  return changed;
}

/** The upload with every tracked change accepted. An upload without tracked changes is returned as the very same bytes. */
export async function acceptTrackedChanges(docx: Uint8Array): Promise<Uint8Array> {
  const files = await unzip(docx);
  return acceptTrackedChangesInFiles(files) ? zip(files) : docx;
}
