/**
 * Producer: works around a fault in `docxodus`'s `compareDocuments` engine when a single
 * run (`<w:r>`) mixes field elements (`<w:fldChar>`, `<w:instrText>`, `<w:delInstrText>`)
 * with `<w:t>` text runs in the same `<w:r>` (observed on real Claude-converted DOCX files).
 *
 * Although valid OOXML, `docxodus` emits changed words from such mixed runs outside
 * `<w:ins>` / `<w:del>` wrappers, causing every tracked-change and static-redline check
 * to fail. Splitting each child element into its own `<w:r>` (cloning `<w:rPr>` and
 * run attributes) preserves identical document semantics and formatting while letting the
 * compare engine track every edit accurately.
 */
import { DOMParser, XMLSerializer, type Element as El } from '@xmldom/xmldom';
import { NS } from '../common/namespaces';
import { unzip, zip, type ZipEntries } from '../common/zip';

const W = NS.w;

const STORY_PART_RE = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/i;

const childElements = (el: El): El[] => {
  const out: El[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1) out.push(n as El);
  }
  return out;
};

const isW = (el: El | null | undefined, localName: string): el is El =>
  !!el && el.namespaceURI === W && el.localName === localName;

const isFieldElement = (el: El): boolean =>
  isW(el, 'fldChar') || isW(el, 'instrText') || isW(el, 'delInstrText');

/**
 * Splits any `<w:r>` in a WordprocessingML part that combines `<w:fldChar>`,
 * `<w:instrText>`, or `<w:delInstrText>` with other content elements into separate
 * `<w:r>` elements, cloning `<w:rPr>` and run attributes onto each split run.
 * Returns the updated XML string if any run was split, or `undefined` if unchanged.
 */
export function splitMixedFieldRunsInPart(xml: string): string | undefined {
  if (!xml.includes('fldChar') && !xml.includes('instrText') && !xml.includes('delInstrText')) {
    return undefined;
  }

  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const liveRuns = doc.getElementsByTagNameNS(W, 'r');
  const runs: El[] = [];
  for (let i = 0; i < liveRuns.length; i++) {
    runs.push(liveRuns.item(i) as unknown as El);
  }

  let changed = false;
  for (const run of runs) {
    const parent = run.parentNode;
    if (!parent) continue;

    const children = childElements(run);
    const rPr = children.find((c) => isW(c, 'rPr'));
    const nonRpr = children.filter((c) => !isW(c, 'rPr'));
    if (nonRpr.length <= 1 || !nonRpr.some(isFieldElement)) {
      continue;
    }

    for (const child of nonRpr) {
      const newRun = doc.createElementNS(run.namespaceURI ?? W, run.tagName);
      for (let i = 0; i < run.attributes.length; i++) {
        const attr = run.attributes.item(i);
        if (!attr) continue;
        if (attr.namespaceURI) {
          newRun.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
        } else {
          newRun.setAttribute(attr.name, attr.value);
        }
      }
      if (rPr) {
        newRun.appendChild(rPr.cloneNode(true));
      }
      newRun.appendChild(child);
      parent.insertBefore(newRun, run);
    }
    parent.removeChild(run);
    changed = true;
  }

  return changed ? new XMLSerializer().serializeToString(doc) : undefined;
}

/** Splits mixed field/text runs in all Word story parts inside an unzipped package map. */
export function splitMixedFieldRunsInFiles(files: ZipEntries): boolean {
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  let changed = false;
  for (const [name, bytes] of files) {
    if (!STORY_PART_RE.test(name)) continue;
    const xml = decoder.decode(bytes);
    const updated = splitMixedFieldRunsInPart(xml);
    if (updated !== undefined && updated !== xml) {
      files.set(name, encoder.encode(updated));
      changed = true;
    }
  }
  return changed;
}

/** Splits mixed field/text runs in a `.docx` buffer; returns original bytes when none exist. */
export async function splitMixedFieldRuns(docx: Uint8Array): Promise<Uint8Array> {
  const files = await unzip(docx);
  return splitMixedFieldRunsInFiles(files) ? zip(files) : docx;
}
